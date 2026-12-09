#!/usr/bin/env python3
"""Conversor de fatura Excel (.xlsx / .xls) para CSV mantendo apenas as colunas desejadas."""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

TARGET_COLUMNS = ["Data", "Lançamento", "Parcelamento", "Valor", "Titularidade"]

COLUMN_ALIASES = {
    "data": "Data",
    "lancamento": "Lançamento",
    "lancamentol": "Lançamento",
    "parcelamento": "Parcelamento",
    "valor": "Valor",
    "titularidade": "Titularidade",
}

BUILTIN_DATE_FORMAT_IDS = set(range(14, 23)) | {45, 46, 47}
SUPPORTED_EXTENSIONS = {".xlsx", ".xls"}


def normalize_header(value: Any) -> str:
    """Normaliza um cabeçalho removendo acentos, espaços extras e caixa."""
    if value is None:
        return ""
    text = str(value).strip()
    nfkd = unicodedata.normalize("NFKD", text)
    ascii_text = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", ascii_text).lower()


def format_cell_value(value: Any) -> str:
    """Converte um valor de célula para representação textual limpa no CSV."""
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%d/%m/%Y")
        return value.strftime("%d/%m/%Y %H:%M:%S")
    if isinstance(value, dt.date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{value:.2f}" if round(value, 2) == value else str(value)
    return str(value).strip()


def _parse_decimal_string(text: str) -> Decimal | None:
    """Tenta converter uma string monetária (PT-BR ou EN) em Decimal."""
    cleaned = re.sub(r"(?i)(?:r\s*\$|brl|\$)", "", text)
    cleaned = re.sub(r"\s+", "", cleaned)
    if not cleaned:
        return None

    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        if cleaned.count(",") > 1:
            cleaned = cleaned.replace(",", "")
        else:
            cleaned = cleaned.replace(",", ".")
    elif cleaned.count(".") > 1:
        cleaned = cleaned.replace(".", "")

    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return None


def parse_valor_decimal(value: Any) -> Decimal | None:
    """Converte um valor numérico ou textual da coluna Valor em Decimal."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = str(value).strip()
    if not text:
        return None
    return _parse_decimal_string(text)


def format_valor_value(value: Any) -> str:
    """Formata a coluna Valor com duas casas decimais e vírgula como separador."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)

    dec = parse_valor_decimal(value)
    if dec is None:
        return str(value).strip()

    quantized = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if quantized == 0:
        quantized = Decimal("0.00")
    return f"{quantized:.2f}".replace(".", ",")


def _col_ref_to_index(cell_ref: str) -> int:
    """Converte referência de coluna Excel (ex.: 'AB12') para índice 0-based."""
    col_letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    index = 0
    for ch in col_letters:
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return max(index - 1, 0)


def _is_date_number_format(fmt_code: str) -> bool:
    """Verifica se um código de formato numérico Excel representa data/hora."""
    cleaned = re.sub(r'"[^"]*"', "", fmt_code)
    cleaned = re.sub(r"\[[^\]]*\]", "", cleaned)
    cleaned = re.sub(r"\\.", "", cleaned)
    return bool(re.search(r"[ymdhsa]", cleaned, re.IGNORECASE))


def _excel_serial_to_datetime(serial: float, date_1904: bool) -> dt.datetime:
    """Converte número serial de data do Excel para datetime."""
    base = dt.datetime(1904, 1, 1) if date_1904 else dt.datetime(1899, 12, 30)
    return base + dt.timedelta(days=serial)


def _parse_xlsx_styles(zf: zipfile.ZipFile) -> set[int]:
    """Retorna os índices de estilos (xf) que representam datas no styles.xml."""
    date_style_indices: set[int] = set()
    if "xl/styles.xml" not in zf.namelist():
        return date_style_indices

    root = ET.fromstring(zf.read("xl/styles.xml"))
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

    custom_date_fmts: set[int] = set()
    for num_fmt in root.findall(".//s:numFmts/s:numFmt", ns):
        fmt_id = num_fmt.attrib.get("numFmtId")
        fmt_code = num_fmt.attrib.get("formatCode", "")
        if fmt_id and fmt_id.isdigit() and _is_date_number_format(fmt_code):
            custom_date_fmts.add(int(fmt_id))

    for idx, xf in enumerate(root.findall(".//s:cellXfs/s:xf", ns)):
        num_fmt_id = xf.attrib.get("numFmtId")
        if num_fmt_id and num_fmt_id.isdigit():
            fmt_int = int(num_fmt_id)
            if fmt_int in BUILTIN_DATE_FORMAT_IDS or fmt_int in custom_date_fmts:
                date_style_indices.add(idx)

    return date_style_indices


def _parse_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    """Lê a tabela de strings compartilhadas de um arquivo .xlsx."""
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    strings: list[str] = []
    for si in root.findall("s:si", ns):
        parts = [node.text or "" for node in si.findall(".//s:t", ns)]
        strings.append("".join(parts))
    return strings


def _list_xlsx_sheet_paths(zf: zipfile.ZipFile) -> tuple[list[str], bool]:
    """Lista os caminhos internos das planilhas em ordem e detecta epoch 1904."""
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    wb_pr = wb_root.find(f"{{{ns_main}}}workbookPr")
    date_1904 = False
    if wb_pr is not None:
        date_1904 = wb_pr.attrib.get("date1904") in {"1", "true", "True"}

    rel_map: dict[str, str] = {}
    rels_path = "xl/_rels/workbook.xml.rels"
    if rels_path in zf.namelist():
        rels_root = ET.fromstring(zf.read(rels_path))
        for rel in rels_root:
            rel_id = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if rel_id and target:
                normalized = target.lstrip("/")
                if normalized.startswith("../"):
                    normalized = normalized[3:]
                if not normalized.startswith("xl/"):
                    normalized = f"xl/{normalized}"
                rel_map[rel_id] = normalized

    sheet_paths: list[str] = []
    for sheet in wb_root.findall(f".//{{{ns_main}}}sheet"):
        rid = sheet.attrib.get(f"{{{ns_rel}}}id")
        if rid and rid in rel_map and rel_map[rid] in zf.namelist():
            sheet_paths.append(rel_map[rid])

    if not sheet_paths:
        sheet_paths = sorted(
            name for name in zf.namelist()
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
        )
    return sheet_paths, date_1904


def _read_xlsx_stdlib(path: Path) -> list[list[list[Any]]]:
    """Lê todas as abas de um .xlsx usando apenas a biblioteca padrão do Python."""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    sheets: list[list[list[Any]]] = []

    with zipfile.ZipFile(path, "r") as zf:
        shared_strings = _parse_shared_strings(zf)
        date_styles = _parse_xlsx_styles(zf)
        sheet_paths, date_1904 = _list_xlsx_sheet_paths(zf)

        for sheet_path in sheet_paths:
            root = ET.fromstring(zf.read(sheet_path))
            rows: list[list[Any]] = []
            for row_el in root.findall(f".//{{{ns_main}}}sheetData/{{{ns_main}}}row"):
                row_dict: dict[int, Any] = {}
                max_col = -1
                for cell_el in row_el.findall(f"{{{ns_main}}}c"):
                    ref = cell_el.attrib.get("r", "")
                    col_idx = _col_ref_to_index(ref) if ref else max_col + 1
                    max_col = max(max_col, col_idx)
                    cell_type = cell_el.attrib.get("t", "n")
                    style_idx = cell_el.attrib.get("s")

                    value: Any = None
                    if cell_type == "inlineStr":
                        parts = [t.text or "" for t in cell_el.findall(f".//{{{ns_main}}}t")]
                        value = "".join(parts)
                    else:
                        v_el = cell_el.find(f"{{{ns_main}}}v")
                        raw = v_el.text if v_el is not None else None
                        if raw is None or raw == "":
                            value = None
                        elif cell_type == "s":
                            value = shared_strings[int(raw)]
                        elif cell_type == "b":
                            value = raw == "1"
                        elif cell_type in {"str", "e"}:
                            value = raw
                        else:
                            num = float(raw)
                            if style_idx and style_idx.isdigit() and int(style_idx) in date_styles:
                                value = _excel_serial_to_datetime(num, date_1904)
                            else:
                                value = int(num) if num.is_integer() else num
                    row_dict[col_idx] = value

                if max_col >= 0:
                    rows.append([row_dict.get(i) for i in range(max_col + 1)])
            sheets.append(rows)

    return sheets


def _read_workbook_sheets(path: Path) -> list[list[list[Any]]]:
    """Lê as abas de uma planilha .xlsx ou .xls retornando listas de linhas."""
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        try:
            import openpyxl  # type: ignore
        except ImportError:
            return _read_xlsx_stdlib(path)

        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            return [
                [list(row) for row in sheet.iter_rows(values_only=True)]
                for sheet in wb.worksheets
            ]
        finally:
            wb.close()

    if suffix == ".xls":
        try:
            import xlrd  # type: ignore
        except ImportError as exc:
            raise RuntimeError(
                "Para ler arquivos .xls legados, instale a dependência 'xlrd' "
                "(ex.: pip install xlrd) ou salve a planilha como .xlsx."
            ) from exc

        book = xlrd.open_workbook(str(path))
        sheets: list[list[list[Any]]] = []
        for sheet in book.sheets():
            rows: list[list[Any]] = []
            for r_idx in range(sheet.nrows):
                row_vals: list[Any] = []
                for c_idx in range(sheet.ncols):
                    cell = sheet.cell(r_idx, c_idx)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row_vals.append(xlrd.xldate_as_datetime(cell.value, book.datemode))
                    else:
                        row_vals.append(cell.value)
                rows.append(row_vals)
            sheets.append(rows)
        return sheets

    raise ValueError(f"Formato não suportado: {path.suffix}")


def _map_header_row(row: list[Any]) -> dict[str, int] | None:
    """Tenta mapear uma linha como cabeçalho contendo todas as colunas esperadas."""
    found: dict[str, int] = {}
    for idx, cell in enumerate(row):
        norm = normalize_header(cell)
        canonical = COLUMN_ALIASES.get(norm)
        if canonical and canonical not in found:
            found[canonical] = idx
    if len(found) == len(TARGET_COLUMNS):
        return found
    return None


def _should_ignore_row(lancamento_value: Any) -> bool:
    """Indica se a linha deve ser ignorada (ex.: Pagamento Efetuado)."""
    return "pagamento efetuado" in normalize_header(lancamento_value)


def extract_invoice_rows(sheets: list[list[list[Any]]]) -> list[list[str]]:
    """Extrai as linhas das colunas alvo a partir da aba da fatura."""
    for rows in sheets:
        for row_idx, row in enumerate(rows):
            col_map = _map_header_row(row)
            if col_map is None:
                continue

            extracted: list[list[str]] = []
            total_valor = Decimal("0.00")
            for data_row in rows[row_idx + 1:]:
                if _map_header_row(data_row) is not None:
                    continue

                raw_by_col = {
                    col: (data_row[col_map[col]] if col_map[col] < len(data_row) else None)
                    for col in TARGET_COLUMNS
                }
                if _should_ignore_row(raw_by_col["Lançamento"]):
                    continue

                selected = [
                    (format_valor_value if col == "Valor" else format_cell_value)(
                        raw_by_col[col]
                    )
                    for col in TARGET_COLUMNS
                ]
                if any(val != "" for val in selected):
                    extracted.append(selected)
                    valor_dec = parse_valor_decimal(raw_by_col["Valor"])
                    if valor_dec is not None:
                        total_valor += valor_dec.quantize(
                            Decimal("0.01"), rounding=ROUND_HALF_UP
                        )

            extracted.append(["", "Subtotal", "", format_valor_value(total_valor), ""])
            return extracted

    expected = ", ".join(TARGET_COLUMNS)
    raise ValueError(
        f"Não foi possível encontrar uma linha de cabeçalho com as colunas: {expected}"
    )


def convert_file(
    input_path: Path,
    output_path: Path | None = None,
    sep: str = ",",
) -> Path:
    """Converte uma planilha Excel de fatura em CSV com as colunas filtradas."""
    if not input_path.is_file():
        raise FileNotFoundError(f"Arquivo não encontrado: {input_path}")

    sheets = _read_workbook_sheets(input_path)
    rows = extract_invoice_rows(sheets)

    dest = output_path or input_path.with_suffix(".csv")
    dest.parent.mkdir(parents=True, exist_ok=True)
    with dest.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, delimiter=sep)
        writer.writerow(TARGET_COLUMNS)
        writer.writerows(rows)

    return dest


def collect_excel_files(target: Path, recursive: bool = False) -> list[Path]:
    """Resolve um caminho (arquivo ou diretório) em uma lista de planilhas Excel."""
    if target.is_file():
        if target.suffix.lower() not in SUPPORTED_EXTENSIONS:
            raise ValueError(f"Arquivo '{target.name}' não é .xlsx nem .xls.")
        return [target]

    if target.is_dir():
        candidates = target.rglob("*") if recursive else target.iterdir()
        files = sorted(
            p for p in candidates
            if p.is_file()
            and p.suffix.lower() in SUPPORTED_EXTENSIONS
            and not p.name.startswith("~$")
        )
        if not files:
            raise FileNotFoundError(
                f"Nenhum arquivo .xlsx ou .xls encontrado na pasta: {target}"
            )
        return files

    raise FileNotFoundError(f"Caminho não encontrado: {target}")


def _resolve_input_path(raw_path: str) -> Path:
    """Normaliza o caminho informado via CLI ou arrastado no terminal."""
    cleaned = raw_path.strip().strip("\"'").strip()
    candidate = Path(cleaned).expanduser()
    if not candidate.exists() and "\\" in cleaned:
        unescaped = re.sub(r"\\(.)", r"\1", cleaned)
        unescaped_candidate = Path(unescaped).expanduser()
        if unescaped_candidate.exists():
            candidate = unescaped_candidate
    return candidate.resolve()


def _resolve_output_path(
    excel_file: Path,
    target: Path,
    output_arg: str | None,
) -> Path | None:
    """Define o caminho do CSV de saída para cada planilha convertida."""
    if not output_arg:
        return None
    out = Path(output_arg).expanduser().resolve()
    if target.is_dir():
        return out / excel_file.relative_to(target).with_suffix(".csv")
    if out.is_dir():
        return out / f"{excel_file.stem}.csv"
    return out


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Interpreta os argumentos da linha de comando."""
    parser = argparse.ArgumentParser(
        description=(
            "Converte todas as planilhas de fatura (.xlsx/.xls) de uma pasta "
            "(ou um arquivo específico) para CSVs individuais mantendo apenas "
            "Data, Lançamento, Parcelamento, Valor e Titularidade."
        )
    )
    parser.add_argument(
        "caminho",
        nargs="?",
        help="Caminho da pasta com as faturas ou de um arquivo Excel específico.",
    )
    parser.add_argument(
        "-o",
        "--output",
        help=(
            "Pasta de saída (quando a entrada for uma pasta) ou caminho do CSV "
            "(quando a entrada for um único arquivo)."
        ),
    )
    parser.add_argument(
        "-r",
        "--recursivo",
        action="store_true",
        help="Inclui subpastas ao informar uma pasta.",
    )
    parser.add_argument(
        "--sep",
        default=",",
        help="Separador de colunas no CSV (padrão: ','; use ';' se preferir para Excel PT-BR).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    """Ponto de entrada principal do script."""
    args = parse_args(argv)
    raw_path = args.caminho
    if not raw_path:
        raw_path = input("Informe o caminho da pasta (ou arquivo) da fatura: ").strip()

    if not raw_path.strip("\"' "):
        print("Erro: nenhum caminho informado.", file=sys.stderr)
        return 1

    target = _resolve_input_path(raw_path)
    try:
        files = collect_excel_files(target, recursive=args.recursivo)
    except (FileNotFoundError, ValueError) as exc:
        print(f"Erro: {exc}", file=sys.stderr)
        return 1

    input_is_dir = target.is_dir()
    if input_is_dir and args.output and Path(args.output).suffix.lower() == ".csv":
        print(
            "Erro: ao converter uma pasta, --output deve ser uma pasta de destino.",
            file=sys.stderr,
        )
        return 1

    converted = 0
    errors = 0
    for excel_file in files:
        out_path = _resolve_output_path(excel_file, target, args.output)
        try:
            csv_path = convert_file(excel_file, output_path=out_path, sep=args.sep)
            print(f"CSV gerado: {csv_path}")
            converted += 1
        except Exception as exc:
            print(f"Erro ao converter '{excel_file.name}': {exc}", file=sys.stderr)
            errors += 1

    if len(files) > 1 or input_is_dir:
        print(f"Concluído: {converted} arquivo(s) convertido(s), {errors} erro(s).")

    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
