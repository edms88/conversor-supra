import unittest
from datetime import datetime

from conversor import Result, validate_rows


HEADERS = [
    "D. Liquidação",
    "Razão Fornecedor",
    "N.Nota Fiscal",
    "V. Pagamento",
    "V. Desconto",
    "V. Multa Atraso",
    "V. Original",
    "V. Crédito",
]


class FooterValidationTests(unittest.TestCase):
    def test_totalizador_com_drift_de_arredondamento_e_separado(self):
        rows = [
            (1, HEADERS),
            (2, [datetime(2026, 12, 1), "Fornecedor A", "1", 10.00, 0, 0, 10.004, 10.004]),
            (3, [datetime(2026, 12, 2), "Fornecedor B", "2", 20.00, 0, 0, 20.006, 20.006]),
            (4, [None, None, None, 30.01, 0, 0, 30.010, 30.010]),
        ]
        result = Result("teste.xlsx", "Planilha1")

        validate_rows(rows, result)

        self.assertEqual(result.totalizador, 4)
        self.assertFalse(result.erros)
        self.assertEqual(len(result.linhas), 2)

    def test_lancamento_real_com_mais_de_duas_casas_continua_bloqueado(self):
        rows = [
            (1, HEADERS),
            (2, [datetime(2026, 12, 1), "Fornecedor A", "1", 10.005, 0, 0, 10.005, 10.005]),
        ]
        result = Result("teste.xlsx", "Planilha1")

        validate_rows(rows, result)

        self.assertTrue(any("mais de duas casas decimais" in erro for erro in result.erros))

    def test_candidato_a_rodape_sem_conciliacao_nao_e_descartado(self):
        rows = [
            (1, HEADERS),
            (2, [datetime(2026, 12, 1), "Fornecedor A", "1", 10.00, 0, 0, 10.004, 10.004]),
            (3, [datetime(2026, 12, 2), "Fornecedor B", "2", 20.00, 0, 0, 20.006, 20.006]),
            (4, [None, None, None, 99.99, 0, 0, 70.00, 80.00]),
        ]
        result = Result("teste.xlsx", "Planilha1")

        validate_rows(rows, result)

        self.assertIsNone(result.totalizador)
        self.assertTrue(any("campo obrigatório vazio" in erro for erro in result.erros))


if __name__ == "__main__":
    unittest.main()
