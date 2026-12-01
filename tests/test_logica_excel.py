import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

# Permite importar src/cargador_actas.py al ejecutar este script directamente
RAIZ_PROYECTO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ_PROYECTO / "src"))

import cargador_actas as ca


class TestLogicaCargadorExcel(unittest.TestCase):
    def _crear_libro_base(self, ruta_xlsx: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "CONCEJAL"

        ws["A1"] = "PLANILLA DE PRUEBA"
        ws.merge_cells("A1:E1")

        # Fila 5: encabezados (ESCUELA, N° DE MESA y códigos de lista)
        ws["A5"] = "ESCUELA"
        ws["B5"] = "N° DE MESA"
        ws["C5"] = "100 - Partido Uno"
        ws["D5"] = "200 - Partido Dos"
        ws["E5"] = "300 - Partido Tres"

        # Orden intencionalmente NO ordenado numéricamente para verificar que no se reordene
        filas_datos = [
            ("Escuela Norte", 1850, 10, 20, 30),
            (None, 1842, 5, 15, 25),
            ("Escuela Sur", 1901, None, None, None),
            (None, 1899, 1, 2, 3),
        ]

        for idx, (escuela, mesa, v100, v200, v300) in enumerate(filas_datos, start=6):
            if escuela is not None:
                ws.cell(idx, 1, escuela)
            ws.cell(idx, 2, mesa)
            ws.cell(idx, 3, v100)
            ws.cell(idx, 4, v200)
            ws.cell(idx, 5, v300)

        # Celda combinada en columna A para las dos primeras filas
        ws.merge_cells("A6:A7")

        wb.save(ruta_xlsx)
        wb.close()

    def test_completa_por_mesa_sin_reordenar_y_agrega_columna_en_orden(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            ruta = Path(tmpdir) / "prueba_escrutinio.xlsx"
            self._crear_libro_base(ruta)

            wb = openpyxl.load_workbook(ruta)
            acta = ca.CertificadoEscrutinio(
                categoria="CONCEJAL",
                numero_mesa=1901,
                escuela="Escuela Sur",
                resultados=[
                    ca.VotoPartido(codigo_lista=100, nombre_partido="Partido Uno", votos=12),
                    ca.VotoPartido(codigo_lista=150, nombre_partido="Partido Intermedio", votos=7),
                    ca.VotoPartido(codigo_lista=300, nombre_partido="Partido Tres", votos=9),
                ],
            )

            ok, _, info = ca.aplicar_en_workbook(wb, acta)
            self.assertTrue(ok)
            self.assertIsNotNone(info)

            ws = wb["CONCEJAL"]
            # Verifica que se haya respetado el orden original de mesas
            mesas_en_orden = [ws.cell(r, 2).value for r in range(6, 10)]
            self.assertEqual(mesas_en_orden, [1850, 1842, 1901, 1899])

            # Verifica que la columna 150 se haya insertado entre 100 (col C) y 200 (antigua col D)
            encabezados = [
                ws.cell(5, c).value
                for c in range(3, ws.max_column + 1)
                if ws.cell(5, c).value is not None
            ]
            self.assertEqual(
                encabezados,
                [
                    "100 - Partido Uno",
                    "150 - Partido Intermedio",
                    "200 - Partido Dos",
                    "300 - Partido Tres",
                ],
            )

            # Verifica que los votos de la mesa 1901 (fila 8) se hayan cargado en su columna
            self.assertEqual(ws.cell(8, 3).value, 12)  # Lista 100
            self.assertEqual(ws.cell(8, 4).value, 7)   # Lista 150 insertada
            self.assertEqual(ws.cell(8, 6).value, 9)   # Lista 300 desplazada a col F

            wb.close()

    def test_clona_hoja_nueva_sin_afectar_columnas_de_otra_pestana(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            ruta = Path(tmpdir) / "prueba_categorias.xlsx"
            self._crear_libro_base(ruta)

            wb = openpyxl.load_workbook(ruta)
            acta_int = ca.CertificadoEscrutinio(
                categoria="INTENDENTE",
                numero_mesa=1842,
                escuela="Escuela Norte",
                resultados=[
                    ca.VotoPartido(codigo_lista=250, nombre_partido="Lista Nueva Int", votos=18),
                ],
            )

            ok, _, _ = ca.aplicar_en_workbook(wb, acta_int)
            self.assertTrue(ok)
            self.assertIn("INTENDENTE", wb.sheetnames)

            ws_conc = wb["CONCEJAL"]
            ws_int = wb["INTENDENTE"]

            # CONCEJAL no debe tener la columna 250 insertada en INTENDENTE
            enc_conc = [
                ws_conc.cell(5, c).value
                for c in range(3, ws_conc.max_column + 1)
                if ws_conc.cell(5, c).value is not None
            ]
            self.assertNotIn("250 - Lista Nueva Int", enc_conc)

            # INTENDENTE sí debe tenerla en orden numérico y el valor cargado en mesa 1842 (fila 7)
            enc_int = [
                ws_int.cell(5, c).value
                for c in range(3, ws_int.max_column + 1)
                if ws_int.cell(5, c).value is not None
            ]
            self.assertIn("250 - Lista Nueva Int", enc_int)
            col_250 = enc_int.index("250 - Lista Nueva Int") + 3
            self.assertEqual(ws_int.cell(7, col_250).value, 18)

            wb.close()


if __name__ == "__main__":
    unittest.main()