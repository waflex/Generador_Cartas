"""Espacio de trabajo SQLite local: Excel es únicamente una fuente de importación."""
from contextlib import closing
from datetime import datetime
import json
import re
import sqlite3
import uuid
from pathlib import Path

import generar_cartas as g
import catalogo_tutores as ct


def fechas_rotacion(texto):
    """Conserva fechas ambiguas de origen; devuelve las fechas reconocibles."""
    fechas = []
    for valor in re.findall(r"\d{2}-\d{2}-\d{4}", texto or ""):
        try:
            fechas.append(datetime.strptime(valor, "%d-%m-%Y").date())
        except ValueError:
            pass
    return fechas


class EspacioTrabajo:
    def __init__(self, ruta):
        self.ruta = Path(ruta).resolve()
        self.ruta.parent.mkdir(parents=True, exist_ok=True)
        with closing(self.conectar()) as db:
            db.executescript("""
                CREATE TABLE IF NOT EXISTS alumnos(
                  clave TEXT PRIMARY KEY, nombre TEXT NOT NULL,
                  rut TEXT NOT NULL, correo TEXT NOT NULL, area TEXT NOT NULL, tipo TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS rotaciones(
                  codigo TEXT PRIMARY KEY, fecha TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS asignaciones(
                  rotacion TEXT NOT NULL REFERENCES rotaciones(codigo) ON DELETE CASCADE,
                  campo TEXT NOT NULL, nombre TEXT NOT NULL, posicion INTEGER NOT NULL,
                  PRIMARY KEY(rotacion, campo, nombre)
                );
                CREATE TABLE IF NOT EXISTS tutores(
                  id INTEGER PRIMARY KEY, campo TEXT NOT NULL, datos TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS preferencias(
                  clave TEXT PRIMARY KEY, valor TEXT NOT NULL
                );
            """)
            with db:
                db.execute("INSERT OR IGNORE INTO preferencias VALUES(?,?)",("identidad",json.dumps(uuid.uuid4().hex[:12])))
                db.execute("INSERT OR IGNORE INTO preferencias VALUES(?,?)",("revision","1"))

    @classmethod
    def abrir(cls, ruta):
        ruta = Path(ruta).resolve()
        if not ruta.is_file():
            raise ValueError("El espacio de trabajo no existe.")
        with closing(sqlite3.connect(ruta.as_uri()+"?mode=ro",uri=True)) as db:
            tablas={r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            if not {"alumnos","rotaciones","asignaciones","tutores","preferencias"} <= tablas:
                raise ValueError("Este archivo no es un espacio de trabajo del Generador de Cartas.")
            if not db.execute("SELECT 1 FROM preferencias WHERE clave='identidad'").fetchone():
                raise ValueError("Este archivo no tiene una identidad de espacio de trabajo.")
        return cls(ruta)

    def conectar(self):
        db = sqlite3.connect(self.ruta)
        db.execute("PRAGMA foreign_keys = ON")
        return db

    def importar(self, maestro, grilla, tutores, preferencias=None):
        if not maestro or not grilla:
            raise ValueError("El listado y las rotaciones deben contener datos.")
        with closing(self.conectar()) as db, db:
            if db.execute("SELECT COUNT(*) FROM alumnos").fetchone()[0]:
                raise ValueError("El espacio ya tiene datos. Cree uno nuevo para otra importación.")
            db.executemany("INSERT INTO alumnos VALUES(?,?,?,?,?,?)", [
                (k, a["nombre_original"], a.get("rut_fmt", ""), a.get("correo", ""),
                 a.get("area", ""), a.get("tipo", "")) for k,a in maestro.items()
            ])
            for codigo, info in grilla.items():
                db.execute("INSERT INTO rotaciones VALUES(?,?)", (codigo, info["fecha_str"]))
                db.executemany("INSERT INTO asignaciones VALUES(?,?,?,?)",
                    [(codigo,campo,nombre,i) for campo,nombres in info["campos"].items()
                     for i,nombre in enumerate(nombres)])
            db.executemany("INSERT INTO tutores(campo,datos) VALUES(?,?)",
                           [(t["campo"], json.dumps(t,ensure_ascii=False)) for t in tutores])
            db.executemany("INSERT OR REPLACE INTO preferencias VALUES(?,?)",
                           [(k,json.dumps(v,ensure_ascii=False)) for k,v in (preferencias or {}).items()])

    def maestro(self):
        with closing(self.conectar()) as db:
            return {k:{"nombre_original": n,"rut_fmt":rut,"correo":correo,"area":area,"tipo":tipo}
                    for k,n,rut,correo,area,tipo in db.execute("SELECT * FROM alumnos ORDER BY nombre")}

    def grilla(self):
        with closing(self.conectar()) as db:
            datos = {r:{"fecha_str":f,"campos":{}} for r,f in db.execute("SELECT * FROM rotaciones")}
            for r,c,n in db.execute("SELECT rotacion,campo,nombre FROM asignaciones ORDER BY rotacion,campo,posicion"):
                datos[r]["campos"].setdefault(c,[]).append(n)
            return datos

    def tutores(self):
        with closing(self.conectar()) as db:
            return [json.loads(r[0]) for r in db.execute("SELECT datos FROM tutores ORDER BY id")]

    def preferencias(self):
        with closing(self.conectar()) as db:
            return {k:json.loads(v) for k,v in db.execute("SELECT * FROM preferencias")}

    def guardar_preferencias(self, valores):
        with closing(self.conectar()) as db,db:
            db.executemany("INSERT OR REPLACE INTO preferencias VALUES(?,?)",
                           [(k,json.dumps(v,ensure_ascii=False)) for k,v in valores.items()])

    def salida(self, base):
        pref=self.preferencias()
        return Path(base) / f"espacio-{pref['identidad']}" / f"revision-{pref['revision']}"

    @staticmethod
    def _nueva_revision(db):
        db.execute("UPDATE preferencias SET valor=CAST(CAST(valor AS INTEGER)+1 AS TEXT) WHERE clave='revision'")

    def actualizar_rotacion(self, codigo, inicio, fin=""):
        inicio_dt=datetime.strptime(inicio,"%d-%m-%Y").date()
        fin_dt=datetime.strptime(fin,"%d-%m-%Y").date() if fin else inicio_dt
        if fin_dt < inicio_dt:
            raise ValueError("La fecha final no puede ser anterior a la inicial.")
        texto = inicio if not fin else f"{inicio} al {fin}"
        with closing(self.conectar()) as db,db:
            if not db.execute("UPDATE rotaciones SET fecha=? WHERE codigo=?",(texto,codigo)).rowcount:
                raise ValueError("Rotación no encontrada.")
            self._nueva_revision(db)

    def asignar(self, codigo, campo, nombre):
        campo,nombre = campo.strip(),nombre.strip()
        if not campo or not nombre:
            raise ValueError("Seleccione un campo clínico y un alumno.")
        with closing(self.conectar()) as db,db:
            if not db.execute("SELECT 1 FROM alumnos WHERE clave=?",(g.normalizar(nombre),)).fetchone():
                raise ValueError("Alumno no encontrado en el espacio de trabajo.")
            existentes = db.execute("SELECT campo,nombre FROM asignaciones WHERE rotacion=?",(codigo,)).fetchall()
            maestro = self.maestro()
            elegido, _ = g.buscar_alumno(nombre, maestro)
            for campo_prev,nombre_prev in existentes:
                previo,_=g.buscar_alumno(nombre_prev,maestro)
                if previo and elegido and previo["nombre_original"]==elegido["nombre_original"]:
                    raise ValueError(f"El alumno ya está asignado en {codigo}. Quite primero su asignación anterior.")
            pos=db.execute("SELECT COALESCE(MAX(posicion),-1)+1 FROM asignaciones WHERE rotacion=? AND campo=?",(codigo,campo)).fetchone()[0]
            db.execute("INSERT INTO asignaciones VALUES(?,?,?,?)",(codigo,campo,nombre,pos))
            self._nueva_revision(db)

    def quitar(self, codigo, campo, nombre):
        with closing(self.conectar()) as db,db:
            if db.execute("DELETE FROM asignaciones WHERE rotacion=? AND campo=? AND nombre=?",(codigo,campo,nombre)).rowcount:
                self._nueva_revision(db)

    def actualizar_alumno(self, clave, correo, area, tipo):
        with closing(self.conectar()) as db,db:
            if not db.execute("UPDATE alumnos SET correo=?,area=?,tipo=? WHERE clave=?",
                              (correo.strip(),area.strip(),tipo.strip(),clave)).rowcount:
                raise ValueError("Alumno no encontrado.")
            self._nueva_revision(db)

    def actualizar_tutor(self, indice, tutor, correo, contacto):
        with closing(self.conectar()) as db,db:
            fila=db.execute("SELECT id,datos FROM tutores ORDER BY id LIMIT 1 OFFSET ?",(indice,)).fetchone()
            if not fila:
                raise ValueError("Tutor no encontrado.")
            datos=json.loads(fila[1])
            datos.update(tutor=ct.limpiar_nombre(tutor),tutor_texto=tutor,
                tutor_norm=ct._norm(ct.limpiar_nombre(tutor)), contacto=contacto,
                contacto_nombre=ct.limpiar_nombre(contacto),correo_tutor_texto=correo)
            correos=ct.extraer_correos(correo)
            origen="columna" if correos else ""
            if not correos:
                correos=ct.extraer_correos(tutor); origen="tutor" if correos else ""
            if not correos:
                correos=ct.extraer_correos(contacto); origen="contacto" if correos else ""
            datos.update(correos_tutor=correos, correo_tutor="; ".join(correos),correo_tutor_origen=origen)
            db.execute("UPDATE tutores SET datos=? WHERE id=?",(json.dumps(datos,ensure_ascii=False),fila[0]))
            self._nueva_revision(db)
