"""Testes unitários para converter_fatura.py."""

import csv
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import converter_fatura as cf


def _col_letter(idx: int) -> str:
    """Converte índice 0-based para letra de coluna Excel."""
    result = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        result = chr(ord("A") + rem) + result
    return result


def build_minimal_xlsx(
    path: Path,
    sheets: list[tuple[str, list[list[tuple[str, object, int | None]]]]],
) -> None:
    """Cria um arquivo .xlsx válido para testes sem dependências externas.

    Cada célula é uma tupla (tipo, valor, style_idx):
    - tipo 's': string (armazenada em sharedStrings)
    - tipo 'n': número
    - tipo 'inline': inlineStr
    """
    shared_strings: list[str] = []
    ss_index: dict[str, int] = {}

    def get_ss_idx(text: str) -> int:
        if text not in ss_index:
            ss_index[text] = len(shared_strings)
            shared_strings.append(text)
        return ss_index[text]

    sheet_xmls: list[str] = []
    for _, rows in sheets:
        row_xmls: list[str] = []
        for r_idx, row in enumerate(rows, start=1):
            cell_xmls: list[str] = []
            for c_idx, (ctype, val, style) in enumerate(row):
                if val is None:
                    continue
                ref = f"{_col_letter(c_idx)}{r_idx}"
                s_attr = f' s="{style}"' if style is not None else ""
                if ctype == "s":
                    idx = get_ss_idx(str(val))
                    cell_xmls.append(f'<c r="{ref}" t="s"{s_attr}><v>{idx}</v></c>')
                elif ctype == "inline":
                    cell_xmls.append(
                        f'<c r="{ref}" t="inlineStr"{s_attr}><is><t>{escape(str(val))}</t></is></c>'
                    )
                else:
                    cell_xmls.append(f'<c r="{ref}"{s_attr}><v>{val}</v></c>')
            row_xmls.append(f'<row r="{r_idx}">{"".join(cell_xmls)}</row>')
        sheet_xmls.append(
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(row_xmls)}</sheetData>'
            "</worksheet>"
        )

    ss_items = "".join(f"<si><t>{escape(s)}</t></si>" for s in shared_strings)
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
        f"{ss_items}</sst>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<cellXfs count="2">'
        '<xf numFmtId="0"/>'
        '<xf numFmtId="14"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    sheet_defs = "".join(
        f'<sheet name="{escape(name)}" sheetId="{i}" '
        f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        f'r:id="rId{i}"/>'
        for i, (name, _) in enumerate(sheets, start=1)
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{sheet_defs}</sheets></workbook>"
    )

    rel_defs = "".join(
        f'<Relationship Id="rId{i}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{rel_defs}</Relationships>"
    )

    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        for i, xml_content in enumerate(sheet_xmls, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", xml_content)


class TestConverterFatura(unittest.TestCase):
    """Testes de conversão de faturas Excel para CSV."""

    def test_converte_fatura_com_cabecalho_deslocado_e_colunas_extras(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = Path(tmp) / "fatura_itau.xlsx"
            # 46000 em serial Excel (1899-12-30 + 46000 dias) = 09/12/2025
            sheets = [
                ("Resumo", [[("s", "Fatura Mensal", 0)]]),
                (
                    "Lançamentos",
                    [
                        [("s", "Cartão Final 1234", 0)],
                        [],
                        [
                            ("s", "Categoria", 0),
                            ("s", "Data", 0),
                            ("s", "Lançamento", 0),
                            ("s", "Parcelamento", 0),
                            ("s", "Titularidade", 0),
                            ("s", "Valor", 0),
                            ("s", "Observação", 0),
                        ],
                        [
                            ("s", "Pagamento", 0),
                            ("inline", "05/12/2025", 0),
                            ("s", "Pagamento Efetuado", 0),
                            ("s", "-", 0),
                            ("s", "Titular", 0),
                            ("n", -500.0, 0),
                            ("s", "", 0),
                        ],
                        [
                            ("s", "Alimentação", 0),
                            ("n", 46000, 1),
                            ("s", "PADARIA CENTRAL", 0),
                            ("s", "À vista", 0),
                            ("s", "Titular", 0),
                            ("n", 45.9, 0),
                            ("s", "ok", 0),
                        ],
                        # Linha em branco
                        [],
                        # Cabeçalho repetido de cartão adicional
                        [
                            ("s", "Categoria", 0),
                            ("s", "Data", 0),
                            ("s", "Lançamentol", 0),
                            ("s", "Parcelamento", 0),
                            ("s", "Titularidade", 0),
                            ("s", "Valor", 0),
                        ],
                        [
                            ("s", "Compras", 0),
                            ("inline", "10/12/2025", 0),
                            ("inline", "LOJA ONLINE", 0),
                            ("s", "2/6", 0),
                            ("s", "Adicional", 0),
                            ("n", 150, 0),
                        ],
                    ],
                ),
            ]
            build_minimal_xlsx(xlsx_path, sheets)

            csv_path = cf.convert_file(xlsx_path)
            self.assertEqual(csv_path, Path(tmp) / "fatura_itau.csv")

            with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f))

            self.assertEqual(
                rows,
                [
                    ["Data", "Lançamento", "Parcelamento", "Valor", "Titularidade"],
                    ["09/12/2025", "PADARIA CENTRAL", "À vista", "45,90", "Titular"],
                    ["10/12/2025", "LOJA ONLINE", "2/6", "150,00", "Adicional"],
                    ["", "Subtotal", "", "195,90", ""],
                ],
            )

    def test_main_com_diretorio_e_separador_ponto_e_virgula(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            xlsx_path = tmp_dir / "fatura.xlsx"
            lock_path = tmp_dir / "~$fatura.xlsx"
            lock_path.write_text("lock", encoding="utf-8")

            build_minimal_xlsx(
                xlsx_path,
                [
                    (
                        "Fatura",
                        [
                            [
                                ("s", "Data", 0),
                                ("s", "Lançamento", 0),
                                ("s", "Parcelamento", 0),
                                ("s", "Valor", 0),
                                ("s", "Titularidade", 0),
                            ],
                            [
                                ("s", "01/12/2025", 0),
                                ("s", "SUPERMERCADO", 0),
                                ("s", "-", 0),
                                ("n", 210.55, 0),
                                ("s", "Titular", 0),
                            ],
                        ],
                    )
                ],
            )

            exit_code = cf.main([str(tmp_dir), "--sep", ";"])
            self.assertEqual(exit_code, 0)

            out_csv = tmp_dir / "fatura.csv"
            self.assertTrue(out_csv.exists())
            with out_csv.open("r", encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f, delimiter=";"))

            self.assertEqual(
                rows,
                [
                    ["Data", "Lançamento", "Parcelamento", "Valor", "Titularidade"],
                    ["01/12/2025", "SUPERMERCADO", "-", "210,55", "Titular"],
                    ["", "Subtotal", "", "210,55", ""],
                ],
            )

    def test_format_valor_value_duas_casas_e_virgula(self) -> None:
        casos = [
            (150, "150,00"),
            (45.9, "45,90"),
            (210.55, "210,55"),
            (-32.5, "-32,50"),
            (0, "0,00"),
            (-0.0, "0,00"),
            ("R$ 1.234,5", "1234,50"),
            ("R$ -32,5", "-32,50"),
            ("1234.56", "1234,56"),
            ("100", "100,00"),
            (None, ""),
            ("   ", ""),
        ]
        for entrada, esperado in casos:
            with self.subTest(entrada=entrada):
                self.assertEqual(cf.format_valor_value(entrada), esperado)

    def test_converte_todos_arquivos_da_pasta_cada_um_com_seu_csv(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            pasta_faturas = tmp_dir / "Minhas Faturas"
            pasta_sub = pasta_faturas / "2025"
            pasta_sub.mkdir(parents=True)
            pasta_saida = tmp_dir / "CSVs"

            fatura_jan = pasta_faturas / "fatura_jan.xlsx"
            fatura_fev = pasta_faturas / "fatura_fev.xlsx"
            fatura_sub = pasta_sub / "fatura_mar.xlsx"

            def _make_invoice(path: Path, desc: str, valor: float) -> None:
                build_minimal_xlsx(
                    path,
                    [
                        (
                            "Fatura",
                            [
                                [
                                    ("s", "Data", 0),
                                    ("s", "Lançamento", 0),
                                    ("s", "Parcelamento", 0),
                                    ("s", "Valor", 0),
                                    ("s", "Titularidade", 0),
                                ],
                                [
                                    ("s", "01/12/2025", 0),
                                    ("s", "Pagamento Efetuado", 0),
                                    ("s", "-", 0),
                                    ("n", -100.0, 0),
                                    ("s", "Titular", 0),
                                ],
                                [
                                    ("s", "02/12/2025", 0),
                                    ("s", desc, 0),
                                    ("s", "1/1", 0),
                                    ("n", valor, 0),
                                    ("s", "Titular", 0),
                                ],
                            ],
                        )
                    ],
                )

            _make_invoice(fatura_jan, "COMPRA JAN", 120.5)
            _make_invoice(fatura_fev, "COMPRA FEV", 80.0)
            _make_invoice(fatura_sub, "COMPRA MAR", 50.25)

            # Sem --recursivo: converte jan e fev na própria pasta
            exit_code = cf.main([str(pasta_faturas)])
            self.assertEqual(exit_code, 0)
            self.assertTrue((pasta_faturas / "fatura_jan.csv").exists())
            self.assertTrue((pasta_faturas / "fatura_fev.csv").exists())
            self.assertFalse((pasta_sub / "fatura_mar.csv").exists())

            with (pasta_faturas / "fatura_jan.csv").open("r", encoding="utf-8-sig", newline="") as f:
                rows_jan = list(csv.reader(f))
            with (pasta_faturas / "fatura_fev.csv").open("r", encoding="utf-8-sig", newline="") as f:
                rows_fev = list(csv.reader(f))

            self.assertEqual(
                rows_jan,
                [
                    ["Data", "Lançamento", "Parcelamento", "Valor", "Titularidade"],
                    ["02/12/2025", "COMPRA JAN", "1/1", "120,50", "Titular"],
                    ["", "Subtotal", "", "120,50", ""],
                ],
            )
            self.assertEqual(
                rows_fev,
                [
                    ["Data", "Lançamento", "Parcelamento", "Valor", "Titularidade"],
                    ["02/12/2025", "COMPRA FEV", "1/1", "80,00", "Titular"],
                    ["", "Subtotal", "", "80,00", ""],
                ],
            )

            # Com --recursivo e --output para pasta separada
            exit_code_rec = cf.main(
                [str(pasta_faturas), "--recursivo", "-o", str(pasta_saida)]
            )
            self.assertEqual(exit_code_rec, 0)
            self.assertTrue((pasta_saida / "fatura_jan.csv").exists())
            self.assertTrue((pasta_saida / "fatura_fev.csv").exists())
            self.assertTrue((pasta_saida / "2025" / "fatura_mar.csv").exists())

    def test_erro_quando_colunas_nao_existem(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = Path(tmp) / "outra.xlsx"
            build_minimal_xlsx(
                xlsx_path,
                [("Plan1", [[("s", "Data", 0), ("s", "Descricao", 0)]])],
            )
            with self.assertRaises(ValueError):
                cf.convert_file(xlsx_path)


if __name__ == "__main__":
    unittest.main()
