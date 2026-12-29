"""Testes da limpeza de planilha (unittest, sem dependências extras).

Rodar: python -m unittest -v
"""

import contextlib
import io
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

import pandas as pd

from limpeza_planilha import (
    ErroPlanilha,
    _neutralizar_formulas,
    gerar_relatorio,
    limpar,
    main,
    resumir,
)

CSV_EXEMPLO = """cliente ; categoria ; valor ; data
 Maria Silva ; Consultoria ; R$ 1.500,00 ; 05/12/2026
João Souza;Automação;R$ 850,50;2026-12-06
Maria Silva;Consultoria;R$ 1.500,00;05/12/2026
Ana Lima ; Planilhas ; R$ 320,00 ; 07/12/2026
;Automação;R$ 999,99;08/12/2026
Pedro Alves;Automação;R$ 1.200,00;09/12/2026
Ana Lima;Planilhas;R$ 410,75;10/12/2026
"""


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

    def test_valor_vira_decimal(self):
        maria = self.limpo[self.limpo["cliente"] == "Maria Silva"].iloc[0]
        self.assertEqual(maria["valor"], Decimal("1500.00"))
        self.assertTrue(
            all(isinstance(v, Decimal) for v in self.limpo["valor"])
        )

    def test_data_vira_datetime_e_ordena(self):
        self.assertTrue(pd.api.types.is_datetime64_any_dtype(self.limpo["data"]))
        datas = list(self.limpo["data"])
        self.assertEqual(datas, sorted(datas))

    def test_colunas_padronizadas(self):
        self.assertEqual(list(self.limpo.columns), ["cliente", "categoria", "valor", "data"])

    def test_valor_sem_virgula_ponto_decimal(self):
        df = pd.DataFrame(
            {
                "cliente": ["Maria Silva", "João Souza"],
                "categoria": ["Consultoria", "Automação"],
                "valor": ["1234.56", "R$ 850.50"],
                "data": ["05/12/2026", "06/12/2026"],
            }
        )
        limpo = limpar(df).sort_values("cliente")
        self.assertEqual(
            list(limpo["valor"]), [Decimal("850.50"), Decimal("1234.56")]
        )


class TestResumir(unittest.TestCase):
    def test_resumo_por_categoria(self):
        resumo = resumir(limpar(bruto())).set_index("categoria")
        self.assertEqual(list(resumo.columns), ["quantidade", "total", "media"])
        self.assertEqual(resumo.loc["Consultoria", "quantidade"], 1)
        self.assertEqual(resumo.loc["Consultoria", "total"], Decimal("1500.00"))
        self.assertEqual(resumo.loc["Automação", "media"], Decimal("850.50"))
        self.assertEqual(resumo.loc["Planilhas", "total"], Decimal("320.00"))

    def test_soma_exata_em_centavos(self):
        # Em float, 0.1 + 0.2 != 0.3; em Decimal a soma é exata.
        df = pd.DataFrame(
            {
                "cliente": ["Ana", "Bia", "Cida"],
                "categoria": ["Planilhas", "Planilhas", "Planilhas"],
                "valor": ["R$ 0,10", "R$ 0,20", "R$ 19,99"],
                "data": ["05/12/2026", "06/12/2026", "07/12/2026"],
            }
        )
        limpo = limpar(df)
        self.assertEqual(sum(limpo["valor"], Decimal("0")), Decimal("20.29"))
        resumo = resumir(limpo).set_index("categoria")
        self.assertEqual(resumo.loc["Planilhas", "total"], Decimal("20.29"))
        # Dez parcelas de R$ 0,10 fecham exatamente R$ 1,00.
        dez = pd.DataFrame(
            {"categoria": ["X"] * 10, "valor": [Decimal("0.10")] * 10}
        )
        self.assertEqual(resumir(dez).iloc[0]["total"], Decimal("1.00"))

    def test_media_arredonda_ao_centavo_half_up(self):
        # (10,00 + 10,01) / 2 = 10,005 -> 10,01 (HALF_UP, padrão
        # monetário); em float esse meio centavo nem é representável.
        df = pd.DataFrame(
            {
                "cliente": ["Ana", "Bia"],
                "categoria": ["X", "X"],
                "valor": ["R$ 10,00", "R$ 10,01"],
            }
        )
        resumo = resumir(limpar(df))
        self.assertEqual(resumo.iloc[0]["total"], Decimal("20.01"))
        self.assertEqual(resumo.iloc[0]["media"], Decimal("10.01"))

    def test_resumo_sem_categoria_vem_vazio_com_colunas(self):
        resumo = resumir(pd.DataFrame({"cliente": ["Maria"], "valor": [10.0]}))
        self.assertTrue(resumo.empty)
        self.assertEqual(
            list(resumo.columns), ["categoria", "quantidade", "total", "media"]
        )


class TestGerarRelatorio(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.pasta = Path(self._tmp.name)
        self.entrada = self.pasta / "dados.csv"
        self.entrada.write_text(CSV_EXEMPLO, encoding="utf-8")

    def _gerar(self, saida: Path, **kwargs) -> dict:
        with contextlib.redirect_stdout(io.StringIO()):
            return gerar_relatorio(self.entrada, saida, **kwargs)

    def test_xlsx_ler_de_volta(self):
        saida = self.pasta / "relatorio.xlsx"
        resultado = self._gerar(saida)
        self.assertEqual(
            resultado, {"lidas": 7, "relatorio": 5, "saida": str(saida)}
        )
        dados = pd.read_excel(saida, sheet_name="dados_limpos")
        self.assertEqual(len(dados), 5)
        self.assertTrue(pd.api.types.is_numeric_dtype(dados["valor"]))
        resumo = pd.read_excel(saida, sheet_name="resumo").set_index("categoria")
        self.assertEqual(resumo.loc["Automação", "quantidade"], 2)
        self.assertEqual(resumo.loc["Automação", "total"], 2050.50)
        self.assertEqual(resumo.loc["Planilhas", "media"], 365.38)

    def test_csv_gera_dados_e_resumo_ler_de_volta(self):
        saida = self.pasta / "relatorio.csv"
        resultado = self._gerar(saida)  # formato inferido da extensão
        self.assertEqual(resultado["lidas"], 7)
        self.assertEqual(resultado["relatorio"], 5)
        dados = pd.read_csv(saida)
        self.assertEqual(len(dados), 5)
        self.assertIn("Maria Silva", list(dados["cliente"]))
        caminho_resumo = self.pasta / "relatorio_resumo.csv"
        self.assertTrue(caminho_resumo.is_file())
        resumo = pd.read_csv(caminho_resumo).set_index("categoria")
        self.assertEqual(resumo.loc["Consultoria", "total"], 1500.00)
        # Formato de saída idêntico ao de antes do Decimal: número
        # puro no CSV ("1500.0"), sem "R$" nem casas forçadas.
        self.assertIn("Maria Silva,Consultoria,1500.0,", saida.read_text())
        self.assertIn(
            "Consultoria,1,1500.0,1500.0", caminho_resumo.read_text()
        )
        self.assertEqual(resumo.loc["Planilhas", "quantidade"], 2)

    def test_arquivo_inexistente_levanta_erro_planilha(self):
        with self.assertRaises(ErroPlanilha):
            gerar_relatorio(self.pasta / "nao_existe.csv", self.pasta / "s.xlsx")

    def test_arquivo_vazio_levanta_erro_planilha(self):
        vazio = self.pasta / "vazio.csv"
        vazio.write_text("", encoding="utf-8")
        with self.assertRaises(ErroPlanilha):
            gerar_relatorio(vazio, self.pasta / "s.xlsx")

    def test_sem_linhas_validas_levanta_erro_planilha(self):
        invalido = self.pasta / "invalido.csv"
        invalido.write_text(
            "cliente;categoria;valor;data\n;Automação;R$ 10,00;05/12/2026\n",
            encoding="utf-8",
        )
        with self.assertRaises(ErroPlanilha):
            gerar_relatorio(invalido, self.pasta / "s.xlsx")


class TestMain(unittest.TestCase):
    def test_main_arquivo_inexistente_retorna_1(self):
        with tempfile.TemporaryDirectory() as pasta:
            saida = Path(pasta) / "relatorio.xlsx"
            with contextlib.redirect_stderr(io.StringIO()) as stderr:
                codigo = main([str(Path(pasta) / "nao_existe.csv"), str(saida)])
            self.assertEqual(codigo, 1)
            self.assertIn("não encontrado", stderr.getvalue())
            self.assertFalse(saida.exists())


class TestNeutralizarFormulas(unittest.TestCase):
    def test_prefixa_celulas_que_virariam_formula(self):
        df = pd.DataFrame({"a": ["=1+1", "+cmd", "-2", "@soma", "normal", 10]})
        self.assertEqual(
            _neutralizar_formulas(df)["a"].tolist(),
            ["'=1+1", "'+cmd", "'-2", "'@soma", "normal", 10],
        )


if __name__ == "__main__":
    unittest.main()
