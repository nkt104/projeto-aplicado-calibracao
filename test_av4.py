"""Testes de domínio do fluxo integrado AV4, executados em banco temporário."""
import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path

APP_PATH = Path(__file__).with_name("07_gerador_certificado.py")
spec = importlib.util.spec_from_file_location("app_av4_test", APP_PATH)
app = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = app
spec.loader.exec_module(app)


class TestIntegracaoAV4(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.entrada = app.gerar_modelo(self.root / "entrada.xlsx")
        self.db = self.root / "teste.sqlite"
        self.saida = self.root / "saidas"

    def test_importa_emite_um_aprovado_e_um_reprovado(self):
        res, pdfs = app.processar(self.entrada, self.db, self.saida)
        self.assertEqual(res["importadas"], 2)
        self.assertEqual({status for _, status in pdfs}, {"APROVADO", "REPROVADO"})
        self.assertTrue(all(Path(path).is_file() and Path(path).stat().st_size > 1000 for path, _ in pdfs))

    def test_mesmo_arquivo_nao_duplica(self):
        app.importar_planilha(self.entrada, self.db)
        res = app.importar_planilha(self.entrada, self.db)
        self.assertTrue(res["arquivo_repetido"])
        self.assertEqual(res["importadas"], 0)
        with app.preparar_banco(self.db).conexao() as c:
            self.assertEqual(c.execute("SELECT COUNT(*) FROM medicao").fetchone()[0], 2)

    def test_colisao_de_evento_interrompe_sem_sobrescrever(self):
        app.importar_planilha(self.entrada, self.db)
        from openpyxl import load_workbook
        wb = load_workbook(self.entrada)
        ws = wb["Medicoes"]
        ws.cell(3, 1, "DEMO-APROVADO")
        wb.save(self.root / "colisao.xlsx")
        wb.close()
        with self.assertRaisesRegex(ValueError, "já existe"):
            app.importar_planilha(self.root / "colisao.xlsx", self.db)
        with app.preparar_banco(self.db).conexao() as c:
            self.assertEqual(c.execute("SELECT COUNT(*) FROM medicao").fetchone()[0], 2)

    def test_campo_obrigatorio_e_tolerancia_invertida_rejeitados(self):
        with self.assertRaisesRegex(ValueError, "Campo obrigatório"):
            app.texto_limpo("  ", "tag")
        self.assertRaises(ValueError, app.dom.Medicao, "X", 1, 1, 1, "A", 1, .1, -.1, 1, 1, "teste")

    def test_report_atividade(self):
        origem = Path(__file__).with_name("Registro_MMC_UC.xlsx")
        if not origem.exists():
            self.skipTest("Planilha da atividade não disponível neste diretório")
        res, relatorios = app.processar_report(origem, self.db, self.saida, "UC-01", "DC-01", "Tecnico exemplo", "Setor exemplo")
        self.assertEqual(res["importadas"], 14)
        self.assertEqual(relatorios[0][1], "REPROVADO")
        repetida, _ = app.processar_report(origem, self.db, self.saida, "UC-01", "DC-01", "Tecnico exemplo", "Setor exemplo")
        self.assertTrue(repetida["arquivo_repetido"])
        with app.preparar_banco(self.db).conexao() as c:
            self.assertEqual(c.execute("SELECT COUNT(*) FROM medicao").fetchone()[0], 14)


if __name__ == "__main__":
    unittest.main(verbosity=2)
