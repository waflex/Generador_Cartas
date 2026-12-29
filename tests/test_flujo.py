import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from collections import Counter

import openpyxl
import catalogo_tutores as ct
import generar_cartas as g
import planilla_correos as pc
from demo_datos import crear_ejemplo


class FlujoTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.base = Path(self.tmp.name)
        self.f = crear_ejemplo(self.base)
        self.maestro = g.cargar_maestro(self.f["maestro"])
        self.grilla = g.parsear_grilla(self.f["grilla"])
        self.catalogo = ct.leer_catalogo(self.f["tutores"])

    def test_prioridad_correo(self):
        self.assertEqual(self.catalogo[0]["correos_tutor"], ["tutor-norte@example.invalid"])
        self.assertEqual(self.catalogo[0]["correo_tutor_origen"], "tutor")
        self.assertEqual(self.catalogo[1]["correos_tutor"], ["centro-sur@example.invalid"])
        wb = openpyxl.load_workbook(self.f["tutores"])
        wb.active.cell(2, 5, "explicito@example.invalid")
        wb.save(self.f["tutores"])
        wb.close()
        self.assertEqual(ct.leer_catalogo(self.f["tutores"])[0]["correos_tutor"], ["explicito@example.invalid"])

    def test_coincidencias(self):
        self.assertEqual(g.buscar_alumno("Ejemplo Alfa Ada", self.maestro)[1], "parcial")
        self.assertIsNone(g.buscar_alumno("Ejemplo Al Ada", self.maestro)[0])
        self.assertIsNone(g.buscar_alumno("Ejemplo", self.maestro)[0])

    def test_duplicados_maestro(self):
        wb = openpyxl.load_workbook(self.f["maestro"])
        wb.active.append(["00000005-0", "Ejemplo Alfa, Ada", "otra@example.invalid"])
        wb.save(self.f["maestro"])
        wb.close()
        with self.assertRaises(ValueError):
            g.cargar_maestro(self.f["maestro"])

    def test_carta_incompleta(self):
        campo = next(iter(self.grilla["R1"]["campos"]))
        self.grilla["R1"]["campos"][campo].append("Alumno Desconocido")
        docs, faltantes = self.generar("R1")
        self.assertEqual(len(docs), 1)
        self.assertEqual(len(faltantes), 1)

    def generar(self, rot):
        return g.procesar_rotacion(rot, self.grilla, self.maestro,
            self.f["salida"], True, self.f["carta"], log=lambda *a: None)

    def test_generacion_y_planilla(self):
        docs = []
        for rot in self.grilla:
            resultado, faltantes = self.generar(rot)
            self.assertFalse(faltantes)
            docs.extend(resultado)
        self.assertEqual(len(docs), 6)
        salida = self.f["salida"] / "Correos.xlsx"
        res = pc.exportar_planilla(self.grilla, self.maestro, list(self.grilla),
            self.f["salida"], salida, "Demo", generados=docs, catalogo=self.catalogo)
        self.assertEqual(res["alumnos"], 12)
        self.assertEqual(res["grupos_sin_tutor"], 0)
        self.assertTrue(salida.is_file())

    def test_no_cartas_fuera_de_fecha(self):
        docs, _ = self.generar("R1")
        campo = next(iter(self.grilla["R1"]["campos"]))
        self.assertEqual(pc._cartas_campo("R1", campo, "01-01-2030",
            self.f["salida"], docs), [])

    def test_formula_como_texto(self):
        wb = openpyxl.Workbook()
        pc._escribir_hoja(wb.active, ["Nombre"], [{"Nombre": "=1+1"}])
        self.assertEqual(wb.active["A2"].data_type, "s")

    def test_borradores_mock_sin_envio(self):
        docs, _ = self.generar("R1")
        with patch.object(pc, "_obtener_outlook") as obtener:
            outlook = obtener.return_value
            resultado = pc.crear_borradores_outlook(
                self.grilla, self.maestro, ["R1"], self.f["salida"], "Demo",
                generados=docs, catalogo=self.catalogo,
                correo_template=self.f["correo"], modo="grupo_presentacion")
            self.assertEqual(resultado["creados"], 2)
            self.assertEqual(outlook.CreateItem.call_count, 2)
            outlook.CreateItem.return_value.Send.assert_not_called()
        with patch.object(pc, "_obtener_outlook") as obtener:
            resultado = pc.crear_borradores_outlook(
                self.grilla, self.maestro, ["R1"], self.f["salida"], "Demo",
                generados=docs, catalogo=self.catalogo + [dict(self.catalogo[0])],
                correo_template=self.f["correo"], modo="grupo_presentacion")
            self.assertEqual(resultado["creados"], 1)
            self.assertTrue(resultado["errores"])


if __name__ == "__main__":
    unittest.main()
