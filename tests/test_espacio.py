from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from hashlib import sha256

import generar_cartas as g
import catalogo_tutores as ct
import planilla_correos as pc
from demo_datos import crear_ejemplo
from espacio_trabajo import EspacioTrabajo, fechas_rotacion


class EspacioTest(unittest.TestCase):
    def setUp(self):
        temp=TemporaryDirectory();self.addCleanup(temp.cleanup)
        self.base=Path(temp.name);self.f=crear_ejemplo(self.base)
        self.hashes={k:sha256(self.f[k].read_bytes()).digest() for k in ("maestro","grilla","tutores")}
        self.maestro=g.cargar_maestro(self.f["maestro"])
        self.grilla=g.parsear_grilla(self.f["grilla"])
        self.tutores=ct.leer_catalogo(self.f["tutores"])
        self.esp=EspacioTrabajo(self.base/"trabajo.sqlite3")
        self.esp.importar(self.maestro,self.grilla,self.tutores,{"carrera":"Demo"})

    def test_reabrir_y_no_alterar_excel(self):
        reabierto=EspacioTrabajo(self.esp.ruta)
        self.assertEqual(reabierto.maestro(),self.maestro)
        self.assertEqual(reabierto.grilla(),self.grilla)
        self.assertEqual(reabierto.tutores(),self.tutores)
        self.assertEqual(reabierto.preferencias()["carrera"],"Demo")
        self.assertEqual(self.hashes,{k:sha256(self.f[k].read_bytes()).digest() for k in self.hashes})
        with self.assertRaises(ValueError):
            reabierto.importar(self.maestro,self.grilla,self.tutores)

    def test_fecha_y_revision(self):
        salida=self.esp.salida(self.f["salida"])
        self.esp.actualizar_rotacion("R1","06-01-2027","08-01-2027")
        self.assertEqual(len(fechas_rotacion(self.esp.grilla()["R1"]["fecha_str"])),2)
        self.assertNotEqual(salida,self.esp.salida(self.f["salida"]))
        with self.assertRaises(ValueError):self.esp.actualizar_rotacion("R1","06-01-2027","05-01-2027")

    def test_editar_grupos_alumnos_y_tutores(self):
        campo=next(iter(self.grilla["R1"]["campos"]))
        nombre=self.grilla["R1"]["campos"][campo][0]
        with self.assertRaises(ValueError):self.esp.asignar("R1","Otro campo",nombre)
        self.esp.quitar("R1",campo,nombre)
        self.esp.asignar("R1","Otro campo",nombre)
        self.assertIn(nombre,self.esp.grilla()["R1"]["campos"]["Otro campo"])
        self.esp.actualizar_alumno(g.normalizar(nombre),"alumno@example.invalid","Internado","Internado")
        self.assertEqual(self.esp.maestro()[g.normalizar(nombre)]["tipo"],"Internado")
        self.esp.actualizar_tutor(0,"Tutor Ejemplo","nuevo@example.invalid","contacto@example.invalid")
        self.assertEqual(self.esp.tutores()[0]["correo_tutor"],"nuevo@example.invalid")

    def test_generar_sin_excel(self):
        for k in ("maestro","grilla","tutores"):self.f[k].unlink()
        m,gr,t=self.esp.maestro(),self.esp.grilla(),self.esp.tutores()
        out=self.esp.salida(self.f["salida"])
        docs,faltantes=g.procesar_rotacion("R1",gr,m,out,True,self.f["carta"],log=lambda *a:None)
        self.assertEqual(len(docs),2);self.assertFalse(faltantes)
        resultado=pc.exportar_planilla(gr,m,["R1"],out,out/"correos.xlsx","Demo",generados=docs,catalogo=t)
        self.assertEqual(resultado["grupos"],2)
