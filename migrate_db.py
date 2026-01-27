import sqlite3
import os

db_dir = r"\\tpssgofs04.tpsouth.corp\SHARE\STAFF\03_WFM\02_MC\MissionControl\2019\16. WOM RETENCION IN\4.Roster Wom+Status"
db_path = os.path.join(db_dir, "asistencia_wom.db")

if os.path.exists(db_path):
    conn = sqlite3.connect(db_path)
    try:
        # Check current type
        cur = conn.execute("PRAGMA table_info(requeridos)")
        columns = cur.fetchall()
        for col in columns:
            if col[1] == 'valor' and col[2].upper() == 'INTEGER':
                print("Migrando tabla requeridos a REAL...")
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
                conn.commit()
                print("Migración completada.")
                break
    except Exception as e:
        print(f"Error en migración: {e}")
    finally:
        conn.close()
else:
    print("Base de datos no encontrada en la ruta por defecto. Se aplicará al crear la nueva.")
