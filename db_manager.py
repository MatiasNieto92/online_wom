import sqlite3
import json
import os
from datetime import datetime

class DatabaseManager:
    def __init__(self, db_dir):
        self.db_dir = db_dir
        self.db_path = os.path.join(db_dir, "asistencia_wom.db")
        self.init_db()

    def get_connection(self):
        try:
            os.makedirs(self.db_dir, exist_ok=True)
            conn = sqlite3.connect(self.db_path, timeout=20)
            conn.row_factory = sqlite3.Row
            return conn
        except Exception as e:
            print(f"Error conectando a la base de datos: {e}")
            return None

    def init_db(self):
        conn = self.get_connection()
        if not conn:
            return
        try:
            # Habilitar modo WAL para mejor concurrencia en red
            conn.execute("PRAGMA journal_mode=WAL")
            with conn:
                # Configuración general (JSON strings para objetos complejos)
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS settings (
                        key TEXT PRIMARY KEY,
                        value TEXT
                    )
                """)

                # Feedbacks de agentes
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS feedbacks (
                        tipo TEXT,
                        usuario TEXT,
                        dia TEXT,
                        feedback TEXT,
                        ampliacion TEXT,
                        fecha_registro TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                        PRIMARY KEY (tipo, usuario, dia)
                    )
                """)

                # Replanificaciones (turnos nuevos)
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS replanificaciones (
                        tipo TEXT,
                        usuario TEXT,
                        dia TEXT,
                        nuevo_turno TEXT,
                        PRIMARY KEY (tipo, usuario, dia)
                    )
                """)

                # Almacenamiento del Roster procesado
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS roster_agentes (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        tipo TEXT,
                        supervisor TEXT,
                        apellido TEXT,
                        nombre TEXT,
                        usuario TEXT,
                        fila_excel INTEGER
                    )
                """)

                conn.execute("""
                    CREATE TABLE IF NOT EXISTS roster_turnos (
                        agente_id INTEGER,
                        dia TEXT,
                        tipo_turno TEXT,
                        valor TEXT,
                        FOREIGN KEY(agente_id) REFERENCES roster_agentes(id)
                    )
                """)

                # Requeridos
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS requeridos (
                        tipo TEXT,
                        dia_mes INTEGER,
                        franja TEXT,
                        valor REAL,
                        PRIMARY KEY (tipo, dia_mes, franja)
                    )
                """)

                # Migración automática de INTEGER a REAL si fuera necesario
                cur = conn.execute("PRAGMA table_info(requeridos)")
                for col in cur.fetchall():
                    if col[1] == 'valor' and col[2].upper() == 'INTEGER':
                        conn.execute("ALTER TABLE requeridos RENAME TO requeridos_old")
                        conn.execute("""
                            CREATE TABLE requeridos (
                                tipo TEXT,
                                dia_mes INTEGER,
                                franja TEXT,
                                valor REAL,
                                PRIMARY KEY (tipo, dia_mes, franja)
                            )
                        """)
                        conn.execute("INSERT INTO requeridos SELECT * FROM requeridos_old")
                        conn.execute("DROP TABLE requeridos_old")
                        break

        except Exception as e:
            print(f"Error inicializando base de datos: {e}")
        finally:
            conn.close()

    def set_setting(self, key, value):
        if not isinstance(value, str):
            value = json.dumps(value)
        conn = self.get_connection()
        try:
            with conn:
                conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, value))
        finally:
            conn.close()

    def get_setting(self, key, default=None):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT value FROM settings WHERE key = ?", (key,))
            row = cur.fetchone()
            if row:
                try:
                    return json.loads(row['value'])
                except:
                    return row['value']
            return default
        finally:
            conn.close()

    def guardar_feedback(self, tipo, usuario, dia, feedback, ampliacion):
        conn = self.get_connection()
        try:
            with conn:
                conn.execute("""
                    INSERT OR REPLACE INTO feedbacks (tipo, usuario, dia, feedback, ampliacion, fecha_registro)
                    VALUES (?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
                """, (tipo, usuario, dia, feedback, ampliacion))
        finally:
            conn.close()

    def obtener_feedback(self, tipo, usuario, dia):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT feedback, ampliacion FROM feedbacks WHERE tipo = ? AND usuario = ? AND dia = ?",
                        (tipo, usuario, dia))
            row = cur.fetchone()
            return dict(row) if row else {}
        finally:
            conn.close()

    def obtener_todos_feedbacks_dia(self, tipo, dia):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT usuario, feedback, ampliacion FROM feedbacks WHERE tipo = ? AND dia = ?",
                        (tipo, dia))
            return {row['usuario']: dict(row) for row in cur.fetchall()}
        finally:
            conn.close()

    def obtener_todas_replanificaciones_dia(self, tipo, dia):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT usuario, nuevo_turno FROM replanificaciones WHERE tipo = ? AND dia = ?",
                        (tipo, dia))
            return {row['usuario']: row['nuevo_turno'] for row in cur.fetchall()}
        finally:
            conn.close()

    def borrar_feedback(self, tipo, usuario, dia):
        conn = self.get_connection()
        try:
            with conn:
                conn.execute("DELETE FROM feedbacks WHERE tipo = ? AND usuario = ? AND dia = ?",
                            (tipo, usuario, dia))
                # También borrar replanificación si existe
                conn.execute("DELETE FROM replanificaciones WHERE tipo = ? AND usuario = ? AND dia = ?",
                            (tipo, usuario, dia))
        finally:
            conn.close()

    def guardar_replanificacion(self, tipo, usuario, dia, nuevo_turno):
        conn = self.get_connection()
        try:
            with conn:
                conn.execute("""
                    INSERT OR REPLACE INTO replanificaciones (tipo, usuario, dia, nuevo_turno)
                    VALUES (?, ?, ?, ?)
                """, (tipo, usuario, dia, nuevo_turno))
        finally:
            conn.close()

    def obtener_replanificaciones(self, tipo=None, usuario=None, dia=None):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            query = "SELECT * FROM replanificaciones WHERE 1=1"
            params = []
            if tipo:
                query += " AND tipo = ?"
                params.append(tipo)
            if usuario:
                query += " AND usuario = ?"
                params.append(usuario)
            if dia:
                query += " AND dia = ?"
                params.append(dia)

            cur.execute(query, params)
            return [dict(row) for row in cur.fetchall()]
        finally:
            conn.close()

    def guardar_roster(self, agentes_inb, agentes_out):
        conn = self.get_connection()
        try:
            with conn:
                conn.execute("DELETE FROM roster_turnos")
                conn.execute("DELETE FROM roster_agentes")
                conn.execute("DELETE FROM sqlite_sequence WHERE name='roster_agentes'")

                for tipo, agentes in [('INB', agentes_inb), ('OUT', agentes_out)]:
                    for ag in agentes:
                        cur = conn.execute("""
                            INSERT INTO roster_agentes (tipo, supervisor, apellido, nombre, usuario, fila_excel)
                            VALUES (?, ?, ?, ?, ?, ?)
                        """, (tipo, ag['supervisor'], ag['apellido'], ag['nombre'], ag['usuario'], ag.get('fila_excel')))

                        agente_id = cur.lastrowid

                        for dia, info in ag['turnos'].items():
                            valor = info.get('valor', '') # Necesitaremos ajustar RosterProcessor para esto
                            # O mejor, guardar el objeto info como JSON
                            conn.execute("""
                                INSERT INTO roster_turnos (agente_id, dia, tipo_turno, valor)
                                VALUES (?, ?, ?, ?)
                            """, (agente_id, dia, info['tipo'], json.dumps(info)))
        finally:
            conn.close()

    def obtener_roster(self, tipo=None):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            query = "SELECT * FROM roster_agentes"
            params = []
            if tipo:
                query += " WHERE tipo = ?"
                params.append(tipo)

            cur.execute(query, params)
            agentes_rows = cur.fetchall()

            resultado = []
            for a_row in agentes_rows:
                agente = dict(a_row)
                cur.execute("SELECT dia, tipo_turno, valor FROM roster_turnos WHERE agente_id = ?", (agente['id'],))
                turnos_rows = cur.fetchall()
                agente['turnos'] = {t['dia']: json.loads(t['valor']) for t in turnos_rows}
                resultado.append(agente)

            return resultado
        finally:
            conn.close()

    def guardar_requeridos(self, tipo, requeridos_por_dia):
        conn = self.get_connection()
        try:
            with conn:
                conn.execute("DELETE FROM requeridos WHERE tipo = ?", (tipo,))
                for dia, franjas in requeridos_por_dia.items():
                    for franja, valor in franjas.items():
                        conn.execute("""
                            INSERT INTO requeridos (tipo, dia_mes, franja, valor)
                            VALUES (?, ?, ?, ?)
                        """, (tipo, dia, franja, valor))
        finally:
            conn.close()

    def obtener_requeridos(self, tipo, dia_mes=None):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            if dia_mes:
                cur.execute("SELECT franja, valor FROM requeridos WHERE tipo = ? AND dia_mes = ?", (tipo, dia_mes))
                return {row['franja']: row['valor'] for row in cur.fetchall()}
            else:
                cur.execute("SELECT dia_mes, franja, valor FROM requeridos WHERE tipo = ?", (tipo,))
                res = {}
                for row in cur.fetchall():
                    if row['dia_mes'] not in res:
                        res[row['dia_mes']] = {}
                    res[row['dia_mes']][row['franja']] = row['valor']
                return res
        finally:
            conn.close()
