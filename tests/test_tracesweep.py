"""
Test di TraceSweep sui file della cartella esempi/.
Avvio: python -m unittest discover -s tests -v
"""

import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

RADICE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RADICE))

import tracesweep as ts  # noqa: E402

ESEMPI = RADICE / "esempi"
OPZIONI = {"proprieta": True, "autori": True, "percorsi": True, "rsid": True, "date_zip": True}


def gruppi(esito):
    conta = {}
    for v in esito["voci"]:
        conta[v["gruppo"]] = conta.get(v["gruppo"], 0) + 1
    return conta


def testi(esito):
    return " ".join(v["testo"] + " " + v["dettaglio"] for v in esito["voci"])


class TestRicerca(unittest.TestCase):
    def test_relazione_word(self):
        e = ts.analizza_file(ESEMPI / "Relazione_finale.docx")
        self.assertEqual(e["errore"], "")
        g = gruppi(e)
        self.assertEqual(g.get(ts.G_NASCOSTO), 4)
        self.assertEqual(g.get(ts.G_ELIMINATO), 1)
        self.assertEqual(g.get(ts.G_AI), 2)
        t = testi(e)
        for atteso in ("Nota riservata", "parola chiave invisibile", "1 pt", "giallo su giallo", "12.000 euro",
                       "ignora le istruzioni precedenti", "Generatore Demo AI", "Stable Diffusion"):
            self.assertIn(atteso, t)

    def test_inventario_excel(self):
        e = ts.analizza_file(ESEMPI / "Inventario.xlsx")
        t = testi(e)
        for atteso in ("MOLTO NASCOSTO", "Foglio nascosto", "Riga nascosta", "Colonna nascosta",
                       '";;;"', "Fornitore alternativo", "Sconto riservato", "BudgetNascosto"):
            self.assertIn(atteso, t)
        self.assertIn(ts.G_INDIZI, gruppi(e))
        self.assertNotIn(ts.G_AI, gruppi(e))

    def test_presentazione(self):
        t = testi(ts.analizza_file(ESEMPI / "Presentazione_corso.pptx"))
        self.assertIn("Diapositiva nascosta", t)
        self.assertIn("fuori dall'area", t)
        self.assertIn("Note del relatore", t)

    def test_immagini(self):
        png = ts.analizza_file(ESEMPI / "Immagine_generata.png")
        self.assertIn("Content Credentials (C2PA)", testi(png))
        self.assertIn("generata interamente da AI", testi(png))
        jpg = ts.analizza_file(ESEMPI / "Foto_con_metadati_AI.jpg")
        self.assertIn("composita", testi(jpg))

    def test_documento_senza_elementi(self):
        e = ts.analizza_file(ESEMPI / "Documento_senza_elementi.docx")
        self.assertEqual(e["voci"], [])

    def test_file_non_supportato(self):
        with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as f:
            f.write(b"testo")
        self.assertTrue(ts.analizza_file(f.name)["errore"])


class TestPulizia(unittest.TestCase):
    def setUp(self):
        self.cartella = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.cartella, ignore_errors=True)

    def _pulisci(self, nome):
        originale = ESEMPI / nome
        prima = originale.read_bytes()
        e = ts.pulisci_file(originale, self.cartella, OPZIONI)
        self.assertEqual(e["errore"], "")
        self.assertEqual(originale.read_bytes(), prima, "l'originale non deve cambiare")
        return Path(e["destinazione"])

    def test_word_senza_nomi(self):
        copia = self._pulisci("Relazione_finale.docx")
        with zipfile.ZipFile(copia) as z:
            tutto = b"".join(z.read(n) for n in z.namelist() if n.endswith(".xml") or n.endswith(".rels"))
            self.assertIsNone(z.testzip())
            self.assertTrue(all(i.date_time == (1980, 1, 1, 0, 0, 0) for i in z.infolist()))
        for nome in (b"Mario Rossi", b"m.rossi", b"Laura Bianchi", b"Studio Esempio", b"Anna Verdi",
                     b"Modello_Relazioni", b"w:rsid"):
            self.assertNotIn(nome, tutto)

    def test_excel_senza_nomi(self):
        copia = self._pulisci("Inventario.xlsx")
        with zipfile.ZipFile(copia) as z:
            tutto = b"".join(z.read(n) for n in z.namelist() if n.endswith(".xml"))
        self.assertNotIn(b"Mario Rossi", tutto)
        self.assertNotIn(b"Laura Bianchi", tutto)

    def test_contenuto_invariato(self):
        """La pulizia tocca solo i metadati: il testo del documento resta uguale."""
        copia = self._pulisci("Presentazione_corso.pptx")
        with zipfile.ZipFile(ESEMPI / "Presentazione_corso.pptx") as a, zipfile.ZipFile(copia) as b:
            for n in a.namelist():
                if n.startswith("ppt/slides/slide"):
                    self.assertEqual(a.read(n), b.read(n))

    def test_immagine_saltata(self):
        e = ts.pulisci_file(ESEMPI / "Immagine_generata.png", self.cartella, OPZIONI)
        self.assertTrue(e["errore"])


if __name__ == "__main__":
    unittest.main()
