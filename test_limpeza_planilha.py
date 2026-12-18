"""Testes da limpeza de planilha (unittest, sem dependências extras).

Rodar: python -m unittest -v
"""

import unittest

import pandas as pd

from limpeza_planilha import limpar


def bruto() -> pd.DataFrame:
    return pd.DataFrame(
        {
            " cliente ": [" Maria Silva ", "João Souza", "Maria Silva", "", "Ana Lima"],
            "categoria": ["Consultoria", "Automação", "Consultoria", "Automação", "Planilhas"],
            "valor": ["R$ 1.500,00", "R$ 850,50", "R$ 1.500,00", "R$ 999,99", "R$ 320,00"],
            "data": ["05/12/2026", "2026-12-06", "05/12/2026", "08/12/2026", "07/12/2026"],
        }
    )


class TestLimpar(unittest.TestCase):
    def setUp(self):
        self.limpo = limpar(bruto())

    def test_remove_duplicado_e_sem_cliente(self):
        # 5 linhas -> sai o duplicado da Maria e a linha sem cliente
        self.assertEqual(len(self.limpo), 3)
        self.assertNotIn("", list(self.limpo["cliente"]))

    def test_valor_vira_numero(self):
        maria = self.limpo[self.limpo["cliente"] == "Maria Silva"].iloc[0]
        self.assertEqual(maria["valor"], 1500.00)
        self.assertTrue(pd.api.types.is_numeric_dtype(self.limpo["valor"]))

    def test_data_vira_datetime_e_ordena(self):
        self.assertTrue(pd.api.types.is_datetime64_any_dtype(self.limpo["data"]))
        datas = list(self.limpo["data"])
        self.assertEqual(datas, sorted(datas))

    def test_colunas_padronizadas(self):
        self.assertEqual(list(self.limpo.columns), ["cliente", "categoria", "valor", "data"])


if __name__ == "__main__":
    unittest.main()
