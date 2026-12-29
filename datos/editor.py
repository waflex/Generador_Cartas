"""Operaciones de edicion directa sobre la base de datos."""

from datetime import datetime

import generar_cartas as g

from .fechas import parsear_rango_fechas, sugerir_periodo
from .importadores import _norm, _norm_rut, _texto


def _ahora():
    return datetime.now().isoformat(timespec="seconds")


class ErrorEdicion(ValueError):
    """Error controlado al crear o modificar datos."""


class EditorDatos:
    def __init__(self, con):
        self.con = con

    # ------------------------------------------------------------------
    # Apoyo
    # ------------------------------------------------------------------
    def _carrera(self, carrera_id):
        fila = self.con.execute(
            "SELECT id, nombre FROM carreras WHERE id = ?", (carrera_id,)
        ).fetchone()
        if not fila:
            raise ErrorEdicion("La carrera seleccionada no existe.")
        return fila

    def _periodo(self, nombre, fecha_inicio="", fecha_fin=""):
        nombre = _texto(nombre)
        if not nombre:
            raise ErrorEdicion("El periodo es obligatorio.")
        fila = self.con.execute(
            "SELECT id, fecha_inicio, fecha_fin FROM periodos WHERE nombre = ?",
            (nombre,),
        ).fetchone()
        if fila:
            inicios = [v for v in (fila["fecha_inicio"], fecha_inicio) if v]
            fines = [v for v in (fila["fecha_fin"], fecha_fin) if v]
            self.con.execute(
                "UPDATE periodos SET fecha_inicio = ?, fecha_fin = ? WHERE id = ?",
                (
                    min(inicios) if inicios else "",
                    max(fines) if fines else "",
                    fila["id"],
                ),
            )
            return fila["id"]
        cur = self.con.execute(
            "INSERT INTO periodos(nombre, fecha_inicio, fecha_fin) VALUES (?, ?, ?)",
            (nombre, fecha_inicio or "", fecha_fin or ""),
        )
        return cur.lastrowid

    def _fechas(self, fecha_inicio, fecha_fin, fecha_texto):
        datos = parsear_rango_fechas(fecha_texto)
        inicio = _texto(fecha_inicio) or datos["fecha_inicio"]
        fin = _texto(fecha_fin) or datos["fecha_fin"]
        if inicio:
            inicio = parsear_rango_fechas(inicio)["fecha_inicio"] or inicio
        if fin:
            fin = parsear_rango_fechas(fin)["fecha_inicio"] or fin
        if inicio and fin and inicio > fin:
            raise ErrorEdicion(
                "La fecha de inicio no puede ser posterior a la de termino."
            )
        texto = _texto(fecha_texto)
        normalizado = datos["fecha_texto_normalizado"]
        if not texto and inicio:
            normalizado = parsear_rango_fechas(inicio)[
                "fecha_texto_normalizado"
            ]
            if fin:
                normalizado = (
                    f"{normalizado} al "
                    f"{parsear_rango_fechas(fin)['fecha_texto_normalizado']}"
                )
            texto = normalizado
        return inicio, fin, texto, normalizado

    # ------------------------------------------------------------------
    # Catalogos de apoyo para formularios
    # ------------------------------------------------------------------
    def carreras(self):
        filas = self.con.execute(
            "SELECT id, nombre, activa FROM carreras ORDER BY nombre"
        )
        return [dict(fila) for fila in filas]

    def periodos(self):
        filas = self.con.execute(
            """
            SELECT id, nombre, fecha_inicio, fecha_fin
            FROM periodos ORDER BY fecha_inicio DESC, nombre DESC
            """
        )
        return [dict(fila) for fila in filas]

    def campos(self, carrera_id=None, centro_id=None, texto=""):
        condiciones = []
        parametros = []
        if carrera_id:
            condiciones.append("cc.carrera_id = ?")
            parametros.append(carrera_id)
        if centro_id:
            condiciones.append(
                """
                EXISTS (
                    SELECT 1 FROM catalogo_registros cr
                    WHERE cr.campo_id = cc.id AND cr.centro_id = ?
                )
                """
            )
            parametros.append(centro_id)
        if texto:
            condiciones.append(
                "(cc.nombre_norm LIKE ? OR cc.nombre_corto LIKE ?)"
            )
            patron = f"%{_norm(texto)}%"
            parametros.extend([patron, patron])
        where = " WHERE " + " AND ".join(condiciones) if condiciones else ""
        filas = self.con.execute(
            f"""
            SELECT cc.id, cc.carrera_id, c.nombre AS carrera,
                   cc.nombre, cc.nombre_corto,
                   (SELECT COUNT(DISTINCT cr.centro_id)
                    FROM catalogo_registros cr
                    WHERE cr.campo_id = cc.id
                      AND cr.centro_id IS NOT NULL) AS centros,
                   (SELECT COUNT(DISTINCT cr.tutor_id)
                    FROM catalogo_registros cr
                    WHERE cr.campo_id = cc.id
                      AND cr.tutor_id IS NOT NULL) AS tutores,
                   (SELECT COUNT(*) FROM asignaciones a
                    WHERE a.campo_id = cc.id) AS asignaciones,
                   (SELECT COUNT(*) FROM catalogo_registros cr
                    WHERE cr.campo_id = cc.id) AS catalogo
            FROM campos_clinicos cc
            JOIN carreras c ON c.id = cc.carrera_id{where}
            ORDER BY c.nombre, cc.nombre
            """,
            parametros,
        )
        return [dict(fila) for fila in filas]

    def alumnos(self, carrera_id=None, texto=""):
        condiciones = []
        parametros = []
        if carrera_id:
            condiciones.append("al.carrera_id = ?")
            parametros.append(carrera_id)
        if texto:
            condiciones.append(
                "(al.nombre_norm LIKE ? OR al.rut_norm LIKE ? OR al.correo LIKE ?)"
            )
            patron = f"%{_norm(texto)}%"
            parametros.extend([patron, patron, patron])
        where = " WHERE " + " AND ".join(condiciones) if condiciones else ""
        filas = self.con.execute(
            f"""
            SELECT al.id, al.carrera_id, c.nombre AS carrera,
                   al.rut, al.nombre, al.correo, al.area, al.tipo
            FROM alumnos al
            JOIN carreras c ON c.id = al.carrera_id{where}
            ORDER BY al.nombre
            """,
            parametros,
        )
        return [dict(fila) for fila in filas]

    def centros(self, texto=""):
        condiciones = []
        parametros = []
        if texto:
            condiciones.append(
                "(nombre_norm LIKE ? OR direccion_norm LIKE ? OR contacto LIKE ?)"
            )
            patron = f"%{_norm(texto)}%"
            parametros.extend([patron, patron, patron])
        where = " WHERE " + " AND ".join(condiciones) if condiciones else ""
        filas = self.con.execute(
            f"""
            SELECT id, nombre, direccion, contacto, hora_ingreso
            FROM centros_clinicos{where}
            ORDER BY nombre, direccion
            """,
            parametros,
        )
        return [dict(fila) for fila in filas]

    def tutores(self, texto=""):
        condiciones = []
        parametros = []
        if texto:
            condiciones.append("(nombre_norm LIKE ? OR correo LIKE ?)")
            patron = f"%{_norm(texto)}%"
            parametros.extend([patron, patron])
        where = " WHERE " + " AND ".join(condiciones) if condiciones else ""
        filas = self.con.execute(
            f"""
            SELECT id, nombre, correo, correo_origen
            FROM tutores{where}
            ORDER BY nombre
            """,
            parametros,
        )
        return [dict(fila) for fila in filas]

    # ------------------------------------------------------------------
    # Rotaciones
    # ------------------------------------------------------------------
    def listar_rotaciones(self, carrera="", texto=""):
        condiciones = []
        parametros = []
        if carrera:
            condiciones.append("c.nombre_norm = ?")
            parametros.append(_norm(carrera))
        if texto:
            condiciones.append(
                "(r.codigo LIKE ? OR r.fecha_texto LIKE ? OR p.nombre LIKE ?)"
            )
            patron = f"%{_texto(texto)}%"
            parametros.extend([patron, patron, patron])
        where = " WHERE " + " AND ".join(condiciones) if condiciones else ""
        filas = self.con.execute(
            f"""
            SELECT r.id, r.carrera_id, r.periodo_id,
                   c.nombre AS carrera, p.nombre AS periodo,
                   r.codigo, r.fecha_inicio, r.fecha_fin, r.fecha_texto,
                   r.fecha_texto_normalizado,
                   (SELECT COUNT(*) FROM asignaciones a
                    WHERE a.rotacion_id = r.id) AS asignaciones
            FROM rotaciones r
            JOIN carreras c ON c.id = r.carrera_id
            JOIN periodos p ON p.id = r.periodo_id{where}
            ORDER BY p.fecha_inicio DESC, c.nombre,
                     CAST(SUBSTR(r.codigo, 2) AS INTEGER), r.codigo
            """,
            parametros,
        )
        return [dict(fila) for fila in filas]

    def obtener_rotacion(self, rotacion_id):
        fila = self.con.execute(
            """
            SELECT r.id, r.carrera_id, r.periodo_id,
                   c.nombre AS carrera, p.nombre AS periodo,
                   r.codigo, r.fecha_inicio, r.fecha_fin, r.fecha_texto,
                   r.fecha_texto_normalizado
            FROM rotaciones r
            JOIN carreras c ON c.id = r.carrera_id
            JOIN periodos p ON p.id = r.periodo_id
            WHERE r.id = ?
            """,
            (rotacion_id,),
        ).fetchone()
        if not fila:
            raise ErrorEdicion("La rotacion ya no existe.")
        datos = dict(fila)
        asignaciones = self.con.execute(
            """
            SELECT a.id, a.alumno_id, a.campo_id, a.orden,
                   al.nombre AS alumno, al.rut,
                   cc.nombre AS campo
            FROM asignaciones a
            JOIN alumnos al ON al.id = a.alumno_id
            JOIN campos_clinicos cc ON cc.id = a.campo_id
            WHERE a.rotacion_id = ?
            ORDER BY cc.nombre, a.orden, al.nombre
            """,
            (rotacion_id,),
        )
        datos["asignaciones"] = [dict(item) for item in asignaciones]
        return datos

    def _validar_asignaciones(self, carrera_id, asignaciones):
        resultado = []
        for item in asignaciones or []:
            alumno_id = item.get("alumno_id")
            campo_id = item.get("campo_id")
            orden = item.get("orden", 0)
            alumno = self.con.execute(
                "SELECT id, carrera_id FROM alumnos WHERE id = ?", (alumno_id,)
            ).fetchone()
            if not alumno:
                raise ErrorEdicion("Uno de los alumnos seleccionados no existe.")
            if alumno["carrera_id"] != carrera_id:
                raise ErrorEdicion(
                    "El alumno no pertenece a la carrera de la rotacion."
                )
            campo = self.con.execute(
                "SELECT id, carrera_id FROM campos_clinicos WHERE id = ?",
                (campo_id,),
            ).fetchone()
            if not campo:
                raise ErrorEdicion("Uno de los campos seleccionados no existe.")
            if campo["carrera_id"] != carrera_id:
                raise ErrorEdicion(
                    "El campo clinico no pertenece a la carrera de la rotacion."
                )
            resultado.append((alumno_id, campo_id, int(orden or 0)))
        return resultado

    def _guardar_asignaciones(self, rotacion_id, carrera_id, asignaciones):
        validas = self._validar_asignaciones(carrera_id, asignaciones)
        self.con.execute(
            "DELETE FROM asignaciones WHERE rotacion_id = ?", (rotacion_id,)
        )
        for alumno_id, campo_id, orden in validas:
            self.con.execute(
                """
                INSERT OR IGNORE INTO asignaciones(
                    rotacion_id, alumno_id, campo_id, orden
                ) VALUES (?, ?, ?, ?)
                """,
                (rotacion_id, alumno_id, campo_id, orden),
            )

    def crear_rotacion(self, carrera_id, periodo, codigo, fecha_inicio="",
                       fecha_fin="", fecha_texto="", asignaciones=None):
        carrera = self._carrera(carrera_id)
        codigo = _texto(codigo)
        if not codigo:
            raise ErrorEdicion("El codigo de la rotacion es obligatorio.")
        inicio, fin, texto, normalizado = self._fechas(
            fecha_inicio, fecha_fin, fecha_texto
        )
        periodo = _texto(periodo) or sugerir_periodo(inicio, fin)
        if not periodo:
            raise ErrorEdicion("El periodo es obligatorio.")
        with self.con:
            periodo_id = self._periodo(periodo, inicio, fin)
            try:
                cur = self.con.execute(
                    """
                    INSERT INTO rotaciones(
                        periodo_id, carrera_id, codigo, fecha_inicio, fecha_fin,
                        fecha_texto, fecha_texto_normalizado, creado_en,
                        actualizado_en
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        periodo_id, carrera["id"], codigo, inicio, fin, texto,
                        normalizado, _ahora(), _ahora(),
                    ),
                )
            except Exception as exc:
                if "UNIQUE" in str(exc).upper():
                    raise ErrorEdicion(
                        "Ya existe una rotacion con ese codigo en el periodo."
                    ) from exc
                raise
            rotacion_id = cur.lastrowid
            self._guardar_asignaciones(
                rotacion_id, carrera["id"], asignaciones
            )
        return rotacion_id

    def actualizar_rotacion(self, rotacion_id, periodo, codigo, fecha_inicio="",
                            fecha_fin="", fecha_texto="", asignaciones=None):
        actual = self.obtener_rotacion(rotacion_id)
        codigo = _texto(codigo)
        if not codigo:
            raise ErrorEdicion("El codigo de la rotacion es obligatorio.")
        inicio, fin, texto, normalizado = self._fechas(
            fecha_inicio, fecha_fin, fecha_texto
        )
        periodo = _texto(periodo) or actual["periodo"]
        with self.con:
            periodo_id = self._periodo(periodo, inicio, fin)
            try:
                self.con.execute(
                    """
                    UPDATE rotaciones
                    SET periodo_id = ?, codigo = ?, fecha_inicio = ?,
                        fecha_fin = ?, fecha_texto = ?,
                        fecha_texto_normalizado = ?, actualizado_en = ?
                    WHERE id = ?
                    """,
                    (
                        periodo_id, codigo, inicio, fin, texto, normalizado,
                        _ahora(), rotacion_id,
                    ),
                )
            except Exception as exc:
                if "UNIQUE" in str(exc).upper():
                    raise ErrorEdicion(
                        "Ya existe una rotacion con ese codigo en el periodo."
                    ) from exc
                raise
            if asignaciones is not None:
                self._guardar_asignaciones(
                    rotacion_id, actual["carrera_id"], asignaciones
                )
        return rotacion_id

    def eliminar_rotacion(self, rotacion_id):
        with self.con:
            cur = self.con.execute(
                "DELETE FROM rotaciones WHERE id = ?", (rotacion_id,)
            )
        if cur.rowcount == 0:
            raise ErrorEdicion("La rotacion ya no existe.")

    # ------------------------------------------------------------------
    # Alumnos
    # ------------------------------------------------------------------
    def obtener_alumno(self, alumno_id):
        fila = self.con.execute(
            """
            SELECT al.id, al.carrera_id, c.nombre AS carrera,
                   al.rut, al.nombre, al.correo, al.area, al.tipo
            FROM alumnos al
            JOIN carreras c ON c.id = al.carrera_id
            WHERE al.id = ?
            """,
            (alumno_id,),
        ).fetchone()
        if not fila:
            raise ErrorEdicion("El alumno ya no existe.")
        return dict(fila)

    def contar_asignaciones_alumno(self, alumno_id):
        fila = self.con.execute(
            "SELECT COUNT(*) AS n FROM asignaciones WHERE alumno_id = ?",
            (alumno_id,),
        ).fetchone()
        return fila["n"]

    def _clave_alumno(self, rut_norm, nombre_norm):
        return rut_norm or f"nombre:{nombre_norm}"

    def _validar_alumno(self, carrera_id, rut, nombre, alumno_id=None):
        self._carrera(carrera_id)
        nombre = _texto(nombre)
        if not nombre:
            raise ErrorEdicion("El nombre del alumno es obligatorio.")
        rut = _texto(rut)
        rut_norm = _norm_rut(rut)
        nombre_norm = _norm(nombre)
        clave = self._clave_alumno(rut_norm, nombre_norm)
        fila = self.con.execute(
            "SELECT id FROM alumnos WHERE carrera_id = ? AND clave = ?",
            (carrera_id, clave),
        ).fetchone()
        if fila and fila["id"] != alumno_id:
            raise ErrorEdicion(
                "Ya existe un alumno con ese RUT o nombre en la carrera."
            )
        return {
            "carrera_id": carrera_id,
            "rut": rut,
            "rut_norm": rut_norm,
            "nombre": nombre,
            "nombre_norm": nombre_norm,
            "correo": "",
            "area": "",
            "tipo": "",
            "clave": clave,
        }

    def crear_alumno(self, carrera_id, rut, nombre, correo="", area="", tipo=""):
        datos = self._validar_alumno(carrera_id, rut, nombre)
        datos.update(
            {
                "correo": _texto(correo),
                "area": _texto(area),
                "tipo": _texto(tipo),
            }
        )
        ahora = _ahora()
        with self.con:
            cur = self.con.execute(
                """
                INSERT INTO alumnos(
                    carrera_id, rut, rut_norm, nombre, nombre_norm, correo,
                    area, tipo, clave, creado_en, actualizado_en
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    datos["carrera_id"], datos["rut"], datos["rut_norm"],
                    datos["nombre"], datos["nombre_norm"], datos["correo"],
                    datos["area"], datos["tipo"], datos["clave"], ahora, ahora,
                ),
            )
        return cur.lastrowid

    def actualizar_alumno(self, alumno_id, rut, nombre, correo="", area="", tipo=""):
        actual = self.obtener_alumno(alumno_id)
        datos = self._validar_alumno(
            actual["carrera_id"], rut, nombre, alumno_id
        )
        datos.update(
            {
                "correo": _texto(correo),
                "area": _texto(area),
                "tipo": _texto(tipo),
            }
        )
        with self.con:
            self.con.execute(
                """
                UPDATE alumnos
                SET rut = ?, rut_norm = ?, nombre = ?, nombre_norm = ?,
                    correo = ?, area = ?, tipo = ?, clave = ?,
                    actualizado_en = ?
                WHERE id = ?
                """,
                (
                    datos["rut"], datos["rut_norm"], datos["nombre"],
                    datos["nombre_norm"], datos["correo"], datos["area"],
                    datos["tipo"], datos["clave"], _ahora(), alumno_id,
                ),
            )
        return alumno_id

    def eliminar_alumno(self, alumno_id):
        with self.con:
            self.con.execute(
                "DELETE FROM asignaciones WHERE alumno_id = ?", (alumno_id,)
            )
            cur = self.con.execute(
                "DELETE FROM alumnos WHERE id = ?", (alumno_id,)
            )
        if cur.rowcount == 0:
            raise ErrorEdicion("El alumno ya no existe.")

    # ------------------------------------------------------------------
    # Tutores
    # ------------------------------------------------------------------
    def obtener_tutor(self, tutor_id):
        fila = self.con.execute(
            "SELECT id, nombre, correo, correo_origen FROM tutores WHERE id = ?",
            (tutor_id,),
        ).fetchone()
        if not fila:
            raise ErrorEdicion("El tutor ya no existe.")
        return dict(fila)

    def _validar_tutor(self, nombre, correo, tutor_id=None):
        nombre = _texto(nombre)
        if not nombre:
            raise ErrorEdicion("El nombre del tutor es obligatorio.")
        nombre_norm = _norm(nombre)
        correo = _texto(correo)
        fila = self.con.execute(
            "SELECT id FROM tutores WHERE nombre_norm = ? AND correo = ?",
            (nombre_norm, correo),
        ).fetchone()
        if fila and fila["id"] != tutor_id:
            raise ErrorEdicion("Ya existe un tutor con ese nombre y correo.")
        return nombre, nombre_norm, correo

    def crear_tutor(self, nombre, correo="", origen=""):
        nombre, nombre_norm, correo = self._validar_tutor(nombre, correo)
        ahora = _ahora()
        with self.con:
            cur = self.con.execute(
                """
                INSERT INTO tutores(
                    nombre, nombre_norm, correo, correo_origen, creado_en,
                    actualizado_en
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                (nombre, nombre_norm, correo, _texto(origen), ahora, ahora),
            )
        return cur.lastrowid

    def actualizar_tutor(self, tutor_id, nombre, correo="", origen=""):
        self.obtener_tutor(tutor_id)
        nombre, nombre_norm, correo = self._validar_tutor(
            nombre, correo, tutor_id
        )
        with self.con:
            self.con.execute(
                """
                UPDATE tutores
                SET nombre = ?, nombre_norm = ?, correo = ?,
                    correo_origen = ?, actualizado_en = ?
                WHERE id = ?
                """,
                (
                    nombre, nombre_norm, correo, _texto(origen), _ahora(),
                    tutor_id,
                ),
            )
            self.con.execute(
                """
                UPDATE catalogo_registros
                SET tutor = ?, tutor_norm = ?, correo_tutor = ?,
                    correo_tutor_origen = ?
                WHERE tutor_id = ?
                """,
                (nombre, nombre_norm, correo, _texto(origen), tutor_id),
            )
        return tutor_id

    def eliminar_tutor(self, tutor_id):
        self.obtener_tutor(tutor_id)
        referencias = self.con.execute(
            "SELECT COUNT(*) AS n FROM catalogo_registros WHERE tutor_id = ?",
            (tutor_id,),
        ).fetchone()["n"]
        if referencias:
            raise ErrorEdicion(
                "No se puede eliminar: el tutor esta vinculado al catalogo."
            )
        with self.con:
            self.con.execute(
                "DELETE FROM centro_tutores WHERE tutor_id = ?", (tutor_id,)
            )
            cur = self.con.execute(
                "DELETE FROM tutores WHERE id = ?", (tutor_id,)
            )
        if cur.rowcount == 0:
            raise ErrorEdicion("El tutor ya no existe.")

    # ------------------------------------------------------------------
    # Centros clinicos
    # ------------------------------------------------------------------
    def obtener_centro(self, centro_id):
        fila = self.con.execute(
            """
            SELECT id, nombre, direccion, contacto, hora_ingreso
            FROM centros_clinicos WHERE id = ?
            """,
            (centro_id,),
        ).fetchone()
        if not fila:
            raise ErrorEdicion("El centro ya no existe.")
        return dict(fila)

    def _validar_centro(self, nombre, direccion, centro_id=None):
        nombre = _texto(nombre)
        if not nombre:
            raise ErrorEdicion("El nombre del centro es obligatorio.")
        direccion = _texto(direccion)
        nombre_norm = _norm(nombre)
        direccion_norm = _norm(direccion)
        fila = self.con.execute(
            """
            SELECT id FROM centros_clinicos
            WHERE nombre_norm = ? AND direccion_norm = ?
            """,
            (nombre_norm, direccion_norm),
        ).fetchone()
        if fila and fila["id"] != centro_id:
            raise ErrorEdicion("Ya existe un centro con ese nombre y direccion.")
        return nombre, nombre_norm, direccion, direccion_norm

    def crear_centro(self, nombre, direccion="", contacto="", hora=""):
        nombre, nombre_norm, direccion, direccion_norm = self._validar_centro(
            nombre, direccion
        )
        ahora = _ahora()
        with self.con:
            cur = self.con.execute(
                """
                INSERT INTO centros_clinicos(
                    nombre, nombre_norm, direccion, direccion_norm, contacto,
                    hora_ingreso, creado_en, actualizado_en
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    nombre, nombre_norm, direccion, direccion_norm,
                    _texto(contacto), _texto(hora), ahora, ahora,
                ),
            )
        return cur.lastrowid

    def actualizar_centro(self, centro_id, nombre, direccion="", contacto="", hora=""):
        self.obtener_centro(centro_id)
        nombre, nombre_norm, direccion, direccion_norm = self._validar_centro(
            nombre, direccion, centro_id
        )
        with self.con:
            self.con.execute(
                """
                UPDATE centros_clinicos
                SET nombre = ?, nombre_norm = ?, direccion = ?,
                    direccion_norm = ?, contacto = ?, hora_ingreso = ?,
                    actualizado_en = ?
                WHERE id = ?
                """,
                (
                    nombre, nombre_norm, direccion, direccion_norm,
                    _texto(contacto), _texto(hora), _ahora(), centro_id,
                ),
            )
            self.con.execute(
                """
                UPDATE catalogo_registros
                SET direccion = ?, contacto = ?, hora_ingreso = ?
                WHERE centro_id = ?
                """,
                (_texto(direccion), _texto(contacto), _texto(hora), centro_id),
            )
        return centro_id

    def eliminar_centro(self, centro_id):
        self.obtener_centro(centro_id)
        referencias = self.con.execute(
            "SELECT COUNT(*) AS n FROM catalogo_registros WHERE centro_id = ?",
            (centro_id,),
        ).fetchone()["n"]
        if referencias:
            raise ErrorEdicion(
                "No se puede eliminar: el centro esta vinculado al catalogo."
            )
        with self.con:
            self.con.execute(
                "DELETE FROM centro_tutores WHERE centro_id = ?", (centro_id,)
            )
            cur = self.con.execute(
                "DELETE FROM centros_clinicos WHERE id = ?", (centro_id,)
            )
        if cur.rowcount == 0:
            raise ErrorEdicion("El centro ya no existe.")

    # ------------------------------------------------------------------
    # Campos clinicos
    # ------------------------------------------------------------------
    def obtener_campo(self, campo_id):
        fila = self.con.execute(
            """
            SELECT cc.id, cc.carrera_id, c.nombre AS carrera,
                   cc.nombre, cc.nombre_corto
            FROM campos_clinicos cc
            JOIN carreras c ON c.id = cc.carrera_id
            WHERE cc.id = ?
            """,
            (campo_id,),
        ).fetchone()
        if not fila:
            raise ErrorEdicion("El campo clinico ya no existe.")
        return dict(fila)

    def _validar_campo(self, carrera_id, nombre, corto="", campo_id=None):
        self._carrera(carrera_id)
        nombre = _texto(nombre)
        if not nombre:
            raise ErrorEdicion("El nombre del campo es obligatorio.")
        nombre_norm = _norm(nombre)
        fila = self.con.execute(
            """
            SELECT id FROM campos_clinicos
            WHERE carrera_id = ? AND nombre_norm = ?
            """,
            (carrera_id, nombre_norm),
        ).fetchone()
        if fila and fila["id"] != campo_id:
            raise ErrorEdicion("Ya existe un campo con ese nombre en la carrera.")
        corto = _texto(corto) or g.resumir_campo(nombre)
        return nombre, nombre_norm, corto

    def crear_campo(self, carrera_id, nombre, corto=""):
        nombre, nombre_norm, corto = self._validar_campo(carrera_id, nombre, corto)
        with self.con:
            cur = self.con.execute(
                """
                INSERT INTO campos_clinicos(
                    carrera_id, nombre, nombre_norm, nombre_corto
                ) VALUES (?, ?, ?, ?)
                """,
                (carrera_id, nombre, nombre_norm, corto),
            )
        return cur.lastrowid

    def actualizar_campo(self, campo_id, nombre, corto=""):
        actual = self.obtener_campo(campo_id)
        nombre, nombre_norm, corto = self._validar_campo(
            actual["carrera_id"], nombre, corto, campo_id
        )
        with self.con:
            self.con.execute(
                """
                UPDATE campos_clinicos
                SET nombre = ?, nombre_norm = ?, nombre_corto = ?
                WHERE id = ?
                """,
                (nombre, nombre_norm, corto, campo_id),
            )
            self.con.execute(
                """
                UPDATE catalogo_registros
                SET campo = ?, campo_norm = ?, campo_corto = ?,
                    campo_corto_norm = ?
                WHERE campo_id = ?
                """,
                (nombre, nombre_norm, corto, _norm(corto), campo_id),
            )
        return campo_id

    def eliminar_campo(self, campo_id):
        self.obtener_campo(campo_id)
        referencias = self.con.execute(
            """
            SELECT
              (SELECT COUNT(*) FROM asignaciones WHERE campo_id = ?) +
              (SELECT COUNT(*) FROM catalogo_registros WHERE campo_id = ?) +
              (SELECT COUNT(*) FROM centro_tutores WHERE campo_id = ?) AS n
            """,
            (campo_id, campo_id, campo_id),
        ).fetchone()["n"]
        if referencias:
            raise ErrorEdicion(
                "No se puede eliminar: el campo tiene asignaciones o catalogo."
            )
        with self.con:
            cur = self.con.execute(
                "DELETE FROM campos_clinicos WHERE id = ?", (campo_id,)
            )
        if cur.rowcount == 0:
            raise ErrorEdicion("El campo clinico ya no existe.")
