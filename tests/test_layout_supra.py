import unittest
from datetime import datetime
from decimal import Decimal
from io import BytesIO

from openpyxl import load_workbook

from conversor import (
    Result,
    SUPRA_COLUMNS,
    SUPRA_HEADERS,
    SUPRA_SHEET,
    validate_rows,
    verify_xlsx,
    xlsx_bytes,
)


class LayoutSupraTests(unittest.TestCase):
    def test_exportacao_replica_layout_de_referencia(self):
        result = Result("origem.xlsx", "Dados")
        result.colunas = list(SUPRA_COLUMNS)
        result.linhas = [
            (
                datetime(2026, 9, 1),
                "FORNECEDOR TESTE",
                98757,
                Decimal("1195.40"),
                Decimal("0.00"),
                Decimal("0.00"),
            )
        ]
        result.originais = [2]
        result.totais = {
            "valor": "1195.40",
            "desconto": "0.00",
            "juros": "0.00",
        }

        payload = xlsx_bytes(result)
        verify_xlsx(payload, result)

        book = load_workbook(BytesIO(payload), data_only=False)
        try:
            self.assertEqual(book.sheetnames, [SUPRA_SHEET])
            tab = book[SUPRA_SHEET]
            self.assertEqual(
                [tab.cell(1, col).value for col in range(1, 7)],
                list(SUPRA_HEADERS),
            )
            self.assertTrue(tab["A1"].font.bold)
            self.assertEqual(tab["A1"].alignment.horizontal, "center")
            self.assertEqual(tab["A1"].border.left.style, "thin")
            self.assertEqual(tab["A2"].number_format, "YYYY-MM-DD HH:MM:SS")
            self.assertEqual(tab["C2"].value, 98757)
            self.assertIsInstance(tab["C2"].value, int)
            self.assertEqual(tab["D2"].value, 1195.4)
        finally:
            book.close()

    def test_colunas_extras_da_origem_nao_entram_na_saida(self):
        rows = [
            (
                1,
                [
                    "D. Liquidação",
                    "Razão Fornecedor",
                    "N.Nota Fiscal",
                    "V. Pagamento",
                    "V. Desconto",
                    "V. Multa Atraso",
                    "V. Juros Dia",
                    "Observação",
                ],
            ),
            (
                2,
                [
                    datetime(2026, 9, 1),
                    "FORNECEDOR TESTE",
                    123,
                    10.50,
                    0,
                    0,
                    9.999,
                    "NÃO EXPORTAR",
                ],
            ),
        ]
        result = Result("origem.xlsx", "Dados")

        validate_rows(rows, result)

        self.assertFalse(result.erros)
        self.assertEqual(result.colunas, list(SUPRA_COLUMNS))
        self.assertEqual(len(result.linhas[0]), 6)
        self.assertNotIn("v. juros dia", result.colunas)
        self.assertNotIn("observação", result.colunas)


if __name__ == "__main__":
    unittest.main()
