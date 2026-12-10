import unittest
import tempfile
from pathlib import Path
from app import gerar

class TestAutomacao(unittest.TestCase):
    def test_exemplo(self):
        with tempfile.TemporaryDirectory() as d:
            r=gerar(Path(__file__).with_name('vendas.csv'),d).set_index('indicador').valor
            self.assertAlmostEqual(r['faturamento'],4340)
            self.assertAlmostEqual(r['custo'],1735)
            self.assertAlmostEqual(r['lucro_bruto'],2605)
            self.assertTrue((Path(d)/'relatorio.xlsx').exists())
    def test_invalido(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'erro.csv'; p.write_text('produto\nTeste\n')
            with self.assertRaises(ValueError): gerar(p,d)
